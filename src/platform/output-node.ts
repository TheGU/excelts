import { createWriteStream } from 'node:fs';
import { Readable, Writable } from 'node:stream';
import { setImmediate } from 'node:timers';
import { outputClosed, type ByteSink, type ObservedSink } from './streams.js';

const empty = Buffer.alloc(0);
// ExcelJS retains a partially filled 1 MiB block after a sized read.
// Track only the write offset so consumed chunks can be released.
const blockSize = 1024 * 1024;

class MemoryOutput extends Writable {
  get bufSize() {
    return blockSize;
  }
  get batch() {
    return false;
  }
  #chunks: Buffer[] = [];
  #head = 0;
  #writeOffset = 0;
  #paused = false;
  #corked = false;
  #encoding: string | null = null;
  // Pipes share one private reader. It exists while any of them is attached.
  #reader: Readable | undefined;
  #iterating = false;
  // Set while the pipes or the iterator wait for more bytes.
  #wake: (() => void) | undefined;

  constructor() {
    super();
    this.once('finish', () => this.#notify());
    this.once('close', () => {
      if (!this.writableFinished) {
        this.#reader?.unpipe();
        this.#chunks = [];
        this.#head = 0;
        this.#writeOffset = 0;
        this.#notify();
      }
    });
  }
  // StreamBuf corking holds back pipe delivery until uncork or finish.
  // Corking the Node Writable would also block archive writes and prevent
  // the drain needed to reach finish on a large workbook.
  get corked() {
    return this.#corked;
  }
  override cork() {
    this.#corked = true;
  }
  override uncork() {
    this.#corked = false;
    this.#notify();
  }
  get encoding() {
    return this.#encoding;
  }
  setEncoding(encoding: string | null) {
    // ExcelJS records a label but keeps ZIP chunks binary.
    this.#encoding = encoding;
  }
  get paused() {
    return this.#paused;
  }
  isPaused() {
    return this.#paused;
  }
  pause() {
    this.#paused = true;
  }
  resume() {
    this.#paused = false;
  }
  override _write(chunk: Buffer, _encoding: BufferEncoding, done: (error?: Error | null) => void) {
    const piped = this.#reader !== undefined;
    try {
      if (!piped && !this.#paused && this.listenerCount('data'))
        this.emit('data', Buffer.from(chunk));
      if (!this.destroyed) {
        if (chunk.length) {
          this.#chunks.push(chunk);
          this.#writeOffset = (this.#writeOffset + chunk.length) % blockSize;
        }
        if (!piped) this.emit('readable');
      }
    } catch (error) {
      done(
        error instanceof Error
          ? error
          : new Error('Memory output listener failed', { cause: error }),
      );
      return;
    }
    this.#notify();
    // The archive can be ready all at once. Let a reader empty this buffer
    // before the next chunk, but never wait for it. Callers often commit
    // before they consume the other end of a pipe.
    if (piped || this.#iterating) setImmediate(() => done());
    else done();
  }
  toBuffer(): Buffer | null {
    if (!this.#chunks.length && !this.#writeOffset) return null;
    return Buffer.concat(this.#chunks.slice(this.#head));
  }
  #take(limit: number): Buffer | undefined {
    const chunk = this.#chunks[this.#head];
    if (!chunk) return undefined;
    if (limit < chunk.length) {
      this.#chunks[this.#head] = chunk.subarray(limit);
      return chunk.subarray(0, limit);
    }
    this.#chunks[this.#head++] = empty;
    if (this.#head === this.#chunks.length) {
      this.#chunks = [];
      this.#head = 0;
    }
    return chunk;
  }
  read(size?: number): Buffer {
    if (size !== undefined && (!Number.isSafeInteger(size) || size < 0))
      throw new RangeError('Invalid byte count');
    // ExcelJS StreamBuf treats zero as a request for all unread bytes.
    const drain = size === undefined || size === 0;
    if (drain) this.#writeOffset = 0;
    let remaining = drain ? Infinity : size;
    const chunks: Buffer[] = [];
    while (remaining > 0) {
      const chunk = this.#take(remaining);
      if (!chunk) break;
      chunks.push(chunk);
      remaining -= chunk.length;
    }
    return chunks.length === 1 ? chunks[0]! : Buffer.concat(chunks);
  }

  #notify() {
    const wake = this.#wake;
    this.#wake = undefined;
    wake?.();
  }
  /** One ZIP chunk at a time, null at the end, undefined while more can follow. */
  #next(): Buffer | null | undefined {
    if (this.#corked && !this.writableFinished) return undefined;
    const chunk = this.#take(64 * 1024);
    if (!this.#chunks.length) this.#writeOffset = 0;
    return chunk ?? (this.writableFinished ? null : undefined);
  }
  #pump(reader: Readable) {
    const chunk = this.#next();
    if (chunk === undefined) this.#wake = () => this.#pump(reader);
    else reader.push(chunk);
  }
  // Node handles fan-out, backpressure and failed destinations.
  override pipe<T extends NodeJS.WritableStream>(destination: T, options?: { end?: boolean }): T {
    if (this.#iterating) throw new Error('Memory output already has a reader');
    const reader = (this.#reader ??= new Readable({
      highWaterMark: 0,
      read: () => this.#pump(reader),
    }));
    reader.pipe(destination, options);
    const detached = (source: unknown) => {
      // The destination can lose another source first.
      if (source !== reader) return;
      destination.removeListener('unpipe', detached);
      if (this.#reader !== reader || reader.listenerCount('data')) return;
      // Nothing is attached anymore. Return a chunk that was not delivered.
      const chunk: Buffer | null = reader.read();
      if (chunk) this.#chunks.splice(this.#head, 0, chunk);
      reader.destroy();
      this.#reader = undefined;
      this.#wake = undefined;
    };
    destination.on('unpipe', detached);
    return destination;
  }
  unpipe(destination?: NodeJS.WritableStream): this {
    this.#reader?.unpipe(destination);
    return this;
  }
  // Node's pipeline and other consumers would otherwise treat this Writable
  // as an empty source.
  async *[Symbol.asyncIterator](): AsyncGenerator<Buffer, void> {
    if (this.#iterating || this.#reader) throw new Error('Memory output already has a reader');
    this.#iterating = true;
    try {
      while (true) {
        const chunk = this.#next();
        if (chunk) yield chunk;
        else if (chunk === null) return;
        else if (this.destroyed) throw new Error('Output closed before finish');
        else
          await new Promise<void>((resolve) => {
            this.#wake = resolve;
          });
      }
    } finally {
      this.#iterating = false;
    }
  }
}

/** Observe errors from construction through finish, including between writes. */
export function createOutput(
  stream: ByteSink | undefined,
  filename: string | undefined,
  onFailure: (reason: Error) => void,
) {
  // An HTTP response and streams from other packages are no Node Writable.
  const target: ObservedSink =
    stream ?? (filename === undefined ? new MemoryOutput() : createWriteStream(filename));
  let failed: Error | undefined;
  let complete = false;
  let resolvePending: (() => void) | undefined;
  let rejectPending: ((reason: Error) => void) | undefined;
  function fail(reason: unknown) {
    if (complete || failed) return;
    failed = reason instanceof Error ? reason : new Error('Output failed', { cause: reason });
    rejectPending?.(failed);
    onFailure(failed);
  }
  function close() {
    fail(new Error('Output closed before finish'));
  }
  target.once('error', fail);
  target.once('close', close);
  function cleanup() {
    target.removeListener('error', fail);
    target.removeListener('close', close);
  }
  function wait(event: 'drain' | 'finish', run: () => boolean): Promise<void> {
    if (failed) return Promise.reject(failed);
    // A destination can have closed before the observer was attached.
    if (outputClosed(target)) return Promise.reject(new Error('Output closed before finish'));
    return new Promise<void>((resolve, reject) => {
      function clear() {
        target.removeListener(event, done);
        resolvePending = undefined;
        rejectPending = undefined;
      }
      function done() {
        clear();
        if (event === 'finish') {
          complete = true;
          cleanup();
        }
        resolve();
      }
      resolvePending = done;
      rejectPending = (error) => {
        clear();
        reject(error);
      };
      target.once(event, done);
      try {
        if (run()) done();
      } catch (error) {
        fail(error);
      }
    });
  }
  return {
    stream: target,
    write: (chunk: Uint8Array) => wait('drain', () => target.write(chunk) !== false),
    finish: () =>
      wait('finish', () => {
        target.end();
        return false;
      }),
    // A secondary pipe may be removed during a blocked drain.
    detach() {
      complete = true;
      resolvePending?.();
      cleanup();
    },
    abort(reason: Error) {
      if (complete) return;
      failed ??= reason;
      rejectPending?.(failed);
      if (target.closed) return cleanup();
      // A pending file open or write can still emit an error before close.
      target.once('close', cleanup);
      target.destroy?.();
    },
  };
}
