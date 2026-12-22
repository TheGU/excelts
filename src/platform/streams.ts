import { stopInput } from '#file';
import type { Budget } from '../xlsx/reader/budget.js';

// A structural subset of Node Writable keeps the published API usable without Node types.
export interface ByteSink {
  write(chunk: Uint8Array): unknown;
  end(): unknown;
  once(event: string, listener: (...args: unknown[]) => void): unknown;
  removeListener(event: string, listener: (...args: unknown[]) => void): unknown;
}

// Legacy Node callers may know only Stream at the call site. Exclude
// concrete one-way streams here so they still require the correct direction.
interface BaseStream extends Pick<ByteSink, 'once' | 'removeListener'> {
  pipe(destination: never): unknown;
  readonly readable?: never;
  readonly writable?: never;
}

export type DocumentInput<T> = AsyncIterable<T> | BaseStream;
export type DocumentOutput = ByteSink | BaseStream;

export function readableInput<T>(source: DocumentInput<T>): AsyncIterable<T> {
  if (source && Symbol.asyncIterator in source) return source;
  // Older web streams expose a reader but no async iterator.
  if (typeof ReadableStream !== 'undefined' && source instanceof ReadableStream) return source;
  throw new TypeError('Expected a readable stream or async iterable');
}

export function writableOutput(stream: DocumentOutput): ByteSink {
  if (
    !stream ||
    !('write' in stream) ||
    typeof stream.write !== 'function' ||
    typeof stream.end !== 'function' ||
    typeof stream.once !== 'function' ||
    typeof stream.removeListener !== 'function'
  )
    throw new TypeError('Expected a writable stream');
  return stream;
}

// Each format controls its own deadline and cancellation errors. Keep the
// reader lock and the cleanup path here, including early loop termination.
export async function* sourceChunks<T>(
  source: AsyncIterable<T>,
  next: (iterator: AsyncIterator<T>) => Promise<IteratorResult<T>>,
) {
  const reader: ReadableStreamDefaultReader<T> | undefined =
    typeof ReadableStream !== 'undefined' && source instanceof ReadableStream
      ? source.getReader()
      : undefined;
  function openIterator() {
    const open = source[Symbol.asyncIterator];
    if (typeof open !== 'function')
      throw new TypeError('Expected a readable stream or async iterable');
    return open.call(source);
  }
  const iterator: AsyncIterator<T> = reader
    ? {
        async next() {
          const item = await reader.read();
          return item.done ? { done: true, value: undefined } : { done: false, value: item.value };
        },
      }
    : openIterator();
  let complete = false;
  try {
    while (true) {
      const step = await next(iterator);
      if (step.done) {
        complete = true;
        return;
      }
      yield step.value;
    }
  } finally {
    if (reader) {
      if (!complete) void reader.cancel().catch(() => {});
      reader.releaseLock();
    } else if (!complete) {
      try {
        // A stalled custom iterator can also ignore return().
        stopInput(source);
        void iterator.return?.().catch(() => {});
      } catch {
        // Preserve the original read failure if a custom source throws on close.
      }
    }
  }
}

export async function* inputChunks(source: AsyncIterable<Uint8Array>, budget: Budget) {
  budget.checkpoint();
  for await (const chunk of sourceChunks(source, (iterator) => budget.next(iterator))) {
    budget.checkpoint();
    if (!(chunk instanceof Uint8Array)) throw new TypeError('Expected byte stream');
    budget.take('maxInputBytes', chunk.byteLength);
    yield chunk;
  }
  budget.checkpoint();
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
