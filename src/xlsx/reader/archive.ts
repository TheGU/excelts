import { ZipReader, Uint8ArrayReader } from '@zip.js/zip.js/lib/zip-core-native.js';
import { type Budget, invalid, XlsxReadError } from './budget.js';

export async function openArchive(
  input: Uint8Array,
  budget: Budget,
): Promise<Map<string, Uint8Array>> {
  budget.checkpoint();
  budget.check('maxInputBytes', input.byteLength);
  // Workbook snapshots the caller’s bytes before the first asynchronous operation.
  const reader = new ZipReader(new Uint8ArrayReader(input), {
    strictness: 'strict',
    checkSignature: true,
    checkOverlappingEntry: true,
    useWebWorkers: false,
    ...(budget.signal && { signal: budget.signal }),
  });
  const parts = new Map<string, Uint8Array>();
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
      const output = new Uint8Array(entry.uncompressedSize);
      let offset = 0;
      await entry.getData(
        new WritableStream<Uint8Array>({
          write(chunk) {
            budget.checkpoint();
            budget.take('maxExpandedBytes', chunk.length);
            if (offset + chunk.length > output.length) invalid('ARCHIVE');
            output.set(chunk, offset);
            offset += chunk.length;
          },
        }),
      );
      if (offset !== output.length) invalid('ARCHIVE');
      parts.set(name, output);
    }
    budget.checkpoint();
    return parts;
  } catch (error) {
    if (error instanceof XlsxReadError) throw error;
    budget.checkpoint();
    invalid('ARCHIVE');
  } finally {
    await reader.close();
  }
}
