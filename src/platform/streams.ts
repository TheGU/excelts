import { byteChunk } from '../core/bytes.js';
import { legacyInput, stopInput } from '#file';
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
interface PipeSource extends Pick<ByteSink, 'once' | 'removeListener'> {
  pipe(destination: never): unknown;
}

interface BaseStream extends PipeSource {
  readonly readable?: never;
  readonly writable?: never;
}

export type DocumentInput<T> =
  AsyncIterable<T> | BaseStream | (PipeSource & { readonly readable: boolean });
// Bytes that are not in shared memory.
type OwnBytes = Uint8Array & { readonly buffer: ArrayBuffer };
// The same for a WritableStream of bytes, so that no DOM types are needed.
export interface WebSink {
  getWriter(): {
    readonly ready: Promise<unknown>;
    readonly closed: Promise<unknown>;
    write(chunk: Uint8Array<ArrayBuffer>): Promise<unknown>;
    close(): Promise<unknown>;
    abort(reason?: unknown): Promise<unknown>;
    releaseLock(): void;
  };
}
export type DocumentOutput = ByteSink | BaseStream | WebSink;

export function readableInput<T>(source: DocumentInput<T>): AsyncIterable<T> {
  if (source && Symbol.asyncIterator in source) return source;
  // Older web streams expose a reader but no async iterator.
  if (typeof ReadableStream !== 'undefined' && source instanceof ReadableStream) return source;
  const legacy = legacyInput<T>(source);
  if (legacy) return legacy;
  throw new TypeError('Expected a readable stream or async iterable');
}

// Streams of another realm fail instanceof.
export function isWebSink(stream: DocumentOutput): stream is WebSink {
  return !!stream && 'getWriter' in stream && typeof stream.getWriter === 'function';
}

async function writeWeb(sink: WebSink, source: OwnBytes | (() => Promise<OwnBytes>)) {
  // Throws for a locked stream, before any work.
  const writer = sink.getWriter();
  try {
    const bytes = typeof source === 'function' ? await source() : source;
    await writer.ready;
    // A plain view, also for a Node Buffer.
    await writer.write(new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength));
    await writer.close();
  } catch (error) {
    // A stream that failed by itself refuses this, and the first error stays.
    await writer.abort(error).catch(() => {});
    throw error;
  } finally {
    writer.releaseLock();
  }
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
  for await (const input of sourceChunks(source, (iterator) => budget.next(iterator))) {
    budget.checkpoint();
    const chunk = byteChunk(input);
    if (!chunk) throw new TypeError('Expected byte stream');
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

// Node may have emitted both finish and close before the caller passed us
// the sink. Purely structural sinks can omit these lifecycle properties.
export interface ObservedSink extends ByteSink {
  destroyed?: boolean;
  writableEnded?: boolean;
  closed?: boolean;
  errored?: unknown;
  /** An HTTP/2 response reports only the end of its stream. */
  stream?: { destroyed?: boolean };
  destroy?(): unknown;
}

export function outputClosed(stream: ObservedSink) {
  return (
    stream.destroyed === true ||
    stream.writableEnded === true ||
    stream.closed === true ||
    stream.stream?.destroyed === true
  );
}

export function writeBytes(
  destination: DocumentOutput,
  source: OwnBytes | (() => Promise<OwnBytes>),
): Promise<void> {
  if (isWebSink(destination)) return writeWeb(destination, source);
  return new Promise((resolve, reject) => {
    const stream: ObservedSink = writableOutput(destination);
    let settled = false;
    let ending = false;
    function cleanup() {
      settled = true;
      stream.removeListener('error', fail);
      stream.removeListener('finish', finish);
      stream.removeListener('close', close);
    }
    function fail(error: unknown) {
      if (settled) return;
      cleanup();
      reject(error);
    }
    function close() {
      fail(new Error('Output closed before finish'));
    }
    function finish() {
      if (!ending) return close();
      cleanup();
      resolve();
    }
    // Node sets errored synchronously in destroy(error), then emits the
    // error on a later tick. Keep our listener until that event arrives.
    function preparingFailed(error: unknown) {
      if (!settled && !(stream.destroyed && stream.errored)) fail(error);
    }
    function send(bytes: Uint8Array) {
      if (settled) return;
      try {
        if (outputClosed(stream)) return preparingFailed(new Error('Output closed before finish'));
        stream.write(bytes);
        if (settled) return;
        ending = true;
        stream.end();
      } catch (error) {
        fail(error);
      }
    }

    // A formatter can yield while its caller closes the destination. Keep
    // the listeners installed from preparation through delivery.
    if (outputClosed(stream)) return reject(new Error('Output closed before finish'));
    try {
      stream.once('error', fail);
      stream.once('finish', finish);
      stream.once('close', close);
      if (typeof source === 'function') void source().then(send, preparingFailed);
      else send(source);
    } catch (error) {
      fail(error);
    }
  });
}
