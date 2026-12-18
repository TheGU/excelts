import { createWriteStream } from 'node:fs';
import { Writable } from 'node:stream';
import type { ByteSink } from './streams.js';

class MemoryOutput extends Writable {
  #chunks: Buffer[] = [];
  override _write(chunk: Buffer, _encoding: BufferEncoding, done: (error?: Error | null) => void) {
    this.#chunks.push(chunk);
    done();
  }
  toBuffer(): Buffer {
    return Buffer.concat(this.#chunks);
  }
  read(): Buffer {
    const result = this.toBuffer();
    this.#chunks = [];
    return result;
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
    return new Promise<void>((resolve, reject) => {
      function clear() {
        target.removeListener(event, done);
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
