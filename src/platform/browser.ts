import { observeOutput } from './output.js';
import { isWebSink, type ByteSink, type WebSink } from './streams.js';
import { webOutput } from './web-output.js';

// The file adapter rejects output on this platform, regardless of the label.
export function validateFileEncoding(_encoding?: string): void {}

export async function saveFile(_path: string, _bytes: Uint8Array): Promise<void> {
  throw new Error('File output requires Node.js. Use xlsx.writeBuffer() in the browser.');
}

export function fileSource(_path: string): AsyncIterable<Uint8Array> {
  throw new Error('File input requires Node.js.');
}
export { fileSource as documentSource };

const encoder = new TextEncoder();
export function encodeStreamText(
  text: string,
  encoding: string,
  checkSize: (size: number) => void,
): Uint8Array {
  if (!/^utf-?8$/i.test(encoding))
    throw new TypeError('Only UTF-8 worksheet text works outside Node.js');
  const bytes = encoder.encode(text);
  checkSize(bytes.length);
  return bytes;
}
export async function hashRound(algorithm: string, bytes: Uint8Array<ArrayBuffer>) {
  return new Uint8Array(await crypto.subtle.digest(algorithm, bytes));
}
// The ZIP writer calls this only for tuned zlib options.
export function deflateRaw(): never {
  throw new Error('Only the zip level and store options work outside Node.js');
}
export { createSpool, createWorksheetBuffer } from './browser-spool.js';

export function createOutput(
  stream: ByteSink | WebSink | undefined,
  filename: string | undefined,
  onFailure: (reason: Error) => void,
) {
  if (filename !== undefined)
    throw new TypeError('File output requires Node.js. Pass a WritableStream as stream.');
  if (!stream)
    throw new TypeError('Pass a WritableStream as stream. Memory output requires Node.js.');
  // Worksheet pipes and archive copies take Node streams.
  if (!isWebSink(stream)) throw new Error('Streaming workbooks require Node.js');
  const web = webOutput(stream);
  return observeOutput(web, onFailure, web);
}

export function scheduleStreamEvent(run: () => void): void {
  queueMicrotask(run);
}
export function nextTurn(run: () => void): void {
  setTimeout(run, 0);
}
export { ReaderEvents } from './browser-events.js';
export { stageInput } from './browser-input.js';

export function outputBytes(data: Uint8Array): Uint8Array {
  return data;
}

// Web stream cancellation is handled by the reader that owns the lock.
export function stopInput(_source: AsyncIterable<unknown>): void {}

// Legacy Stream.pipe belongs to the Node adapter.
export function legacyInput<T>(_source: unknown): AsyncIterable<T> | undefined {
  return undefined;
}
