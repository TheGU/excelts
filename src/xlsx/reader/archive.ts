import {
  Reader,
  ZipReader,
  Uint8ArrayReader,
  type EntryGetDataOptions,
  type FileEntry,
} from '@zip.js/zip.js/lib/zip-core-native.js';
import { type Budget, invalid, XlsxReadError } from './budget.js';

const discarded = new Uint8Array();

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
    // ExcelJS drops a leading slash too. The checks below see the name without it.
    normalizeFilename: (name) => (name.startsWith('/') ? name.slice(1) : undefined),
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
      // DEFLATE cannot expand further. Allocate no more than the input can fill.
      if (entry.uncompressedSize > entry.compressedSize * 1032) invalid('ARCHIVE');

      entries.set(name, entry);
    }
    budget.checkpoint();
    return { entries, close: () => reader.close() };
  } catch (error) {
    await reader.close();
    return archiveError(error, budget);
  }
}

// The streaming Zip class of fflate sets the data descriptor flag in the local
// headers and omits it in the directory. All bits that zip.js compares count here.
function omitsDescriptorFlag({ rawBitFlag: listed = 0, localDirectory }: FileEntry): boolean {
  const compared = 0x849,
    descriptor = 0x8;
  const local = localDirectory?.rawBitFlag ?? 0;
  return ((local ^ listed) & compared) === descriptor && (local & descriptor) !== 0;
}

async function extract(
  entry: FileEntry,
  budget: Budget,
  write: (chunk: Uint8Array) => void | Promise<void>,
  signal?: AbortSignal,
) {
  let offset = 0;
  let flagged = false;
  // Without its own check, zip.js lists all differences between the headers.
  // Accept the flag alone, with a descriptor that repeats the directory.
  function checkHeaders() {
    if (flagged && !(entry.warnings?.length === 1 && entry.localDirectory?.dataDescriptor))
      invalid('ARCHIVE');
  }
  const read = (options?: EntryGetDataOptions) =>
    entry.getData(
      new WritableStream<Uint8Array>({
        write(chunk) {
          checkHeaders();
          budget.checkpoint();
          budget.take('maxExpandedBytes', chunk.length);
          offset += chunk.length;
          if (offset > entry.uncompressedSize) invalid('ARCHIVE');
          return write(chunk);
        },
      }),
      { ...options, ...(signal && { signal }) },
    );
  try {
    try {
      await read();
    } catch (error) {
      if (offset || !omitsDescriptorFlag(entry)) throw error;
      flagged = true;
      await read({ checkLocalDirectory: false, checkLocalFilename: true });
      checkHeaders();
    }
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

// Package metadata decides which parts the reader keeps. The bytes of all other
// parts are still inflated, counted and checked before they are discarded.
export async function openArchive(
  input: Uint8Array,
  budget: Budget,
  select: (parts: ReadonlyMap<string, Uint8Array>) => ReadonlySet<string> = (parts) =>
    new Set(parts.keys()),
): Promise<Map<string, Uint8Array>> {
  const archive = await directory(new Uint8ArrayReader(input), budget);
  try {
    const parts = new Map<string, Uint8Array>();
    const pending: [string, FileEntry][] = [];
    for (const [name, entry] of archive.entries) {
      const metadata = name === '[Content_Types].xml' || name.endsWith('.rels');
      parts.set(name, metadata ? await partBytes(entry, budget) : discarded);
      if (!metadata) pending.push([name, entry]);
    }
    const selected = select(parts);
    for (const [name, entry] of pending) {
      if (selected.has(name)) parts.set(name, await partBytes(entry, budget));
      else await extract(entry, budget, () => {});
    }
    budget.checkpoint();
    return parts;
  } finally {
    await archive.close();
  }
}
