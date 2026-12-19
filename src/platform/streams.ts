import { stopInput } from '#file';
import type { Budget } from '../xlsx/reader/budget.js';

// A structural subset of Node Writable keeps the published API usable without Node types.
export interface ByteSink {
  write(chunk: Uint8Array): unknown;
  end(): unknown;
  once(event: string, listener: (...args: unknown[]) => void): unknown;
  removeListener(event: string, listener: (...args: unknown[]) => void): unknown;
}

// Read through the same deadline for every chunk. An arbitrary iterator can
// ignore return(), so never wait for it to settle on the failure path.
export async function* inputChunks(source: AsyncIterable<Uint8Array>, budget: Budget) {
  budget.checkpoint();
  const reader: ReadableStreamDefaultReader<Uint8Array> | undefined =
    typeof ReadableStream !== 'undefined' && source instanceof ReadableStream
      ? source.getReader()
      : undefined;
  const iterator: AsyncIterator<Uint8Array> = reader
    ? {
        async next() {
          const item = await reader.read();
          return item.done ? { done: true, value: undefined } : { done: false, value: item.value };
        },
      }
    : source[Symbol.asyncIterator]();
  let complete = false;
  try {
    while (true) {
      const step = await budget.next(iterator);
      budget.checkpoint();
      if (step.done) {
        complete = true;
        return;
      }
      if (!(step.value instanceof Uint8Array)) throw new TypeError('Expected byte stream');
      budget.take('maxInputBytes', step.value.byteLength);
      yield step.value;
    }
  } finally {
    if (reader) {
      if (!complete) void reader.cancel().catch(() => {});
      reader.releaseLock();
    } else if (!complete) {
      try {
        stopInput(source);
        void iterator.return?.().catch(() => {});
      } catch {
        // Preserve the original read failure if a custom source throws on close.
      }
    }
  }
}

export async function collectBytes(
  source: AsyncIterable<Uint8Array>,
  budget: Budget,
): Promise<Uint8Array> {
  let bytes = new Uint8Array(0);
  let total = 0;
  for await (const chunk of inputChunks(source, budget)) {
    const size = total + chunk.byteLength;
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
