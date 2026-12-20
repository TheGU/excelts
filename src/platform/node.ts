import { Readable } from 'node:stream';
import { writeFile } from 'node:fs/promises';
import { createReadStream } from 'node:fs';

export function validateFileEncoding(encoding?: string) {
  if (!encoding || Buffer.isEncoding(encoding)) return;
  // Node fs accepts the special label "buffer" for reads only.
  const code = encoding === 'buffer' ? 'ERR_UNKNOWN_ENCODING' : 'ERR_INVALID_ARG_VALUE';
  throw Object.assign(new TypeError('Invalid file encoding: ' + encoding), { code });
}

export function saveFile(path: string, bytes: Uint8Array): Promise<void> {
  return writeFile(path, bytes);
}

export function fileSource(path: string): AsyncIterable<Uint8Array> {
  return createReadStream(path);
}

export { createOutput } from './output-node.js';
export { createSpool } from './spool-node.js';

export { stageInput } from './input-node.js';
export { EventEmitter as ReaderEvents } from 'node:events';

export function outputBytes(data: Uint8Array): Uint8Array {
  // Keep the backing store exact even for tiny CSV files and sliced encoders.
  if (data.byteOffset !== 0 || data.byteLength !== data.buffer.byteLength)
    data = Uint8Array.from(data);
  return Buffer.from(data.buffer, data.byteOffset, data.byteLength);
}

// An async iterator's return() alone can wait forever behind a pending read.
export function stopInput(source: AsyncIterable<Uint8Array>): void {
  if (source instanceof Readable) source.destroy();
}
