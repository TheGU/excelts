import type { Budget } from '../xlsx/reader/budget.js';

// A structural subset of Node Writable keeps the published API usable without Node types.
export interface ByteSink {
  write(chunk: Uint8Array): unknown;
  end(): unknown;
  once(event: string, listener: (...args: unknown[]) => void): unknown;
  removeListener(event: string, listener: (...args: unknown[]) => void): unknown;
}

export async function collectBytes(
  source: AsyncIterable<Uint8Array>,
  budget: Budget,
): Promise<Uint8Array> {
  let bytes = new Uint8Array(0);
  let total = 0;
  budget.checkpoint();
  for await (const chunk of source) {
    budget.checkpoint();
    if (!(chunk instanceof Uint8Array)) throw new TypeError('Expected byte stream');
    const size = total + chunk.byteLength;
    budget.check('maxInputBytes', size);
    if (size > bytes.length) {
      const capacity = Math.min(
        budget.limits.maxInputBytes,
        Math.max(size, bytes.length * 2, 4096),
      );
      const next = new Uint8Array(capacity);
      next.set(bytes);
      bytes = next;
    }
    bytes.set(chunk, total);
    total = size;
  }
  budget.checkpoint();
  return bytes.subarray(0, total);
}

export function writeBytes(stream: ByteSink, bytes: Uint8Array): Promise<void> {
  return new Promise((resolve, reject) => {
    function cleanup() {
      stream.removeListener('error', fail);
      stream.removeListener('finish', finish);
      stream.removeListener('close', close);
    }
    function fail(error: unknown) {
      cleanup();
      reject(error);
    }
    function close() {
      fail(new Error('Output closed before finish'));
    }
    function finish() {
      cleanup();
      resolve();
    }
    stream.once('error', fail);
    stream.once('finish', finish);
    stream.once('close', close);
    try {
      stream.write(bytes);
      stream.end();
    } catch (error) {
      fail(error);
    }
  });
}
