// The file adapter rejects output on this platform, regardless of the label.
export function validateFileEncoding(_encoding?: string): void {}

export async function saveFile(_path: string, _bytes: Uint8Array): Promise<void> {
  throw new Error('File output requires Node.js. Use xlsx.writeBuffer() in the browser.');
}

export function fileSource(_path: string): AsyncIterable<Uint8Array> {
  throw new Error('File input requires Node.js.');
}
export { fileSource as documentSource };

export function encodeStreamText(): never {
  throw new Error('Streaming workbooks require Node.js');
}
export function deflateRaw(): never {
  throw new Error('Streaming workbooks require Node.js');
}
export function createWorksheetBuffer(): never {
  throw new Error('Streaming workbooks require Node.js');
}
export function createSpool(): never {
  throw new Error('Streaming workbooks require Node.js');
}
export function createOutput(): never {
  throw new Error('Streaming workbooks require Node.js');
}

export function scheduleStreamEvent(): never {
  throw new Error('Streaming workbooks require Node.js');
}
export function nextTurn(): never {
  throw new Error('Streaming workbooks require Node.js');
}
export class ReaderEvents {
  constructor() {
    throw new Error('Streaming workbooks require Node.js');
  }
}
export function stageInput(): never {
  throw new Error('Streaming workbooks require Node.js');
}

export function outputBytes(data: Uint8Array): Uint8Array {
  return data;
}

// Web stream cancellation is handled by the reader that owns the lock.
export function stopInput(_source: AsyncIterable<unknown>): void {}

// Legacy Stream.pipe belongs to the Node adapter.
export function legacyInput<T>(_source: unknown): AsyncIterable<T> | undefined {
  return undefined;
}
