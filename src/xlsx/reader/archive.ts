import {
  Reader,
  ZipReader,
  Uint8ArrayReader,
  type FileEntry,
} from '@zip.js/zip.js/lib/zip-core-native.js';
import { type Budget, invalid, XlsxReadError } from './budget.js';

function archiveError(error: unknown, budget: Budget): never {
  if (error instanceof XlsxReadError) throw error;
  budget.checkpoint();
  invalid('ARCHIVE');
}

export function randomAccess(source: {
  size: number;
  readUint8Array(index: number, length: number): Promise<Uint8Array>;
}) {
  const reader = new Reader(null);
  reader.size = source.size;
  reader.readUint8Array = (index, length) => source.readUint8Array(index, length);
  return reader;
}

// Validate the entire directory before selecting parts. Expanded bytes are also
// checked as the decoder produces them, independently of declared sizes.
export async function directory(input: Reader<unknown>, budget: Budget) {
  budget.checkpoint();
  budget.check('maxInputBytes', input.size);
  const reader = new ZipReader(input, {
    strictness: 'strict',
    checkSignature: true,
    checkOverlappingEntry: true,
    useWebWorkers: false,
    ...(budget.signal && { signal: budget.signal }),
  });
  const entries = new Map<string, FileEntry>();
  const names = new Set<string>();
  let declared = 0;
  try {
    for await (const entry of reader.getEntriesGenerator()) {
      budget.checkpoint();
      budget.take('maxEntries');
      const name = entry.filename;
      const key = name.normalize('NFC').toLowerCase();
      if (names.has(key) || /[\\?#:\p{Cc}]/u.test(name) || /%(?:2e|2f|5c)/i.test(name))
        invalid('ARCHIVE');
      const segments = (entry.directory ? name.slice(0, -1) : name).split('/');
      if (segments.some((part) => !part || part === '.' || part === '..')) invalid('ARCHIVE');
      names.add(key);
      if (entry.encrypted || entry.zip64 || ![0, 8].includes(entry.compressionMethod))
        invalid('UNSUPPORTED');
      if (entry.directory) {
        if (entry.uncompressedSize !== 0) invalid('ARCHIVE');
        continue;
      }
      budget.check('maxEntryBytes', entry.uncompressedSize);
      declared += entry.uncompressedSize;
      budget.check('maxExpandedBytes', declared);

      entries.set(name, entry);
    }
    budget.checkpoint();
    return { entries, close: () => reader.close() };
  } catch (error) {
    await reader.close();
    return archiveError(error, budget);
  }
}

async function extract(
  entry: FileEntry,
  budget: Budget,
  write: (chunk: Uint8Array) => void | Promise<void>,
  signal?: AbortSignal,
) {
  let offset = 0;
  try {
    await entry.getData(
      new WritableStream<Uint8Array>({
        write(chunk) {
          budget.checkpoint();
          budget.take('maxExpandedBytes', chunk.length);
          offset += chunk.length;
          if (offset > entry.uncompressedSize) invalid('ARCHIVE');
          return write(chunk);
        },
      }),
      signal ? { signal } : undefined,
    );
    if (offset !== entry.uncompressedSize) invalid('ARCHIVE');
  } catch (error) {
    archiveError(error, budget);
  }
}
export async function partBytes(entry: FileEntry, budget: Budget) {
  const output = new Uint8Array(entry.uncompressedSize);
  let offset = 0;
  await extract(entry, budget, (chunk) => {
    output.set(chunk, offset);
    offset += chunk.length;
  });
  return output;
}

export async function* partChunks(entry: FileEntry, budget: Budget) {
  const cancel = new AbortController();
  const signal = budget.signal ? AbortSignal.any([budget.signal, cancel.signal]) : cancel.signal;
  // One outstanding write. The ZIP decoder resumes when the consumer asks for more.
  const channel = new TransformStream<Uint8Array, Uint8Array>();
  const writer = channel.writable.getWriter();
  const reader = channel.readable.getReader();
  const pumping = extract(entry, budget, (chunk) => writer.write(chunk), signal)
    .then(
      () => writer.close(),
      (error) => writer.abort(error),
    )
    .catch(() => {});
  try {
    for (;;) {
      const item = await reader.read();
      if (item.done) break;
      yield item.value;
    }
  } finally {
    cancel.abort();
    await reader.cancel().catch(() => {});
    await pumping;
  }
}
export async function openArchive(
  input: Uint8Array,
  budget: Budget,
): Promise<Map<string, Uint8Array>> {
  const archive = await directory(new Uint8ArrayReader(input), budget);
  try {
    const parts = new Map<string, Uint8Array>();
    for (const [name, entry] of archive.entries) parts.set(name, await partBytes(entry, budget));
    budget.checkpoint();
    return parts;
  } finally {
    await archive.close();
  }
}
