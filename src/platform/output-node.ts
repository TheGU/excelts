import { createWriteStream } from 'node:fs';
import { Readable, Writable } from 'node:stream';
import type { ByteSink } from './streams.js';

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
  #reader: Readable | undefined;

  constructor() {
    super();
    this.once('finish', () => {
      if (this.#reader?.readableFlowing) this.#pump();
      else this.#detach();
    });
    this.once('close', () => {
      if (!this.writableFinished) {
        this.#chunks = [];
        this.#writeOffset = 0;
        this.#detach();
      }
    });
  }
  // StreamBuf corking applies to pipe delivery. Our pipes already wait
  // for finish. Corking the Node Writable would also block archive writes
  // and prevent the drain needed to reach finish on a large workbook.
  get corked() {
    return this.#corked;
  }
  override cork() {
    this.#corked = true;
  }
  override uncork() {
    this.#corked = false;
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
    // The private reader has a data listener for each active pipe. Unpipe
    // and destination errors remove it even if the reader itself survives.
    const piped = this.#reader?.listenerCount('data');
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
    done();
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

  // Drain the finished archive one ZIP chunk at a time without making a
  // second archive-sized buffer. Node handles fan-out and backpressure.
  #pump() {
    if (!this.writableFinished || !this.#reader) return;
    const chunk = this.#take(64 * 1024);
    if (!this.#chunks.length) this.#writeOffset = 0;
    this.#reader.push(chunk ?? null);
  }
  #detach() {
    this.#reader?.unpipe();
    this.#reader?.destroy();
    this.#reader = undefined;
  }
  override pipe<T extends NodeJS.WritableStream>(destination: T, options?: { end?: boolean }): T {
    this.#reader ??= new Readable({ read: () => this.#pump() });
    return this.#reader.pipe(destination, options);
  }
  unpipe(destination?: NodeJS.WritableStream): this {
    this.#reader?.unpipe(destination);
    return this;
  }
}

/** Observe errors from construction through finish, including between writes. */
export function createOutput(
  stream: ByteSink | undefined,
  filename: string | undefined,
  onFailure: (reason: Error) => void,
) {
  const target =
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
    if (target instanceof Writable && (target.destroyed || target.writableEnded))
      return Promise.reject(new Error('Output closed before finish'));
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
      // A pending file open or write can still emit an error before close.
      if (target instanceof Writable && !target.closed) {
        target.once('close', cleanup);
        target.destroy();
      } else cleanup();
    },
  };
}
