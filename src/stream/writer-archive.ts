import { createOutput, outputBytes } from '#file';
import type { ByteSink } from '../platform/streams.js';
import { StreamEvents } from './reader-events.js';
import type { Part } from './zip.js';

interface ArchiveEvents {
  data: Uint8Array;
  entry: { name: string; type: 'file'; store: boolean; sourceType: 'buffer' | 'stream' };
  progress: {
    entries: { total: number; processed: number };
    fs: { totalBytes: number; processedBytes: number };
  };
  finish: void;
  end: void;
  error: Error;
}

type Copy = { output: ReturnType<typeof createOutput>; end: boolean };

// Only the package writer receives the callbacks that feed and finish the archive.
// A consumer can monitor the bytes without acquiring a way to inject ZIP parts.
export class WorkbookArchive extends StreamEvents<ArchiveEvents> {
  readonly #copies = new Map<ByteSink, Copy>();
  readonly #primary: ByteSink;
  readonly #commit: () => Promise<void>;
  readonly #abort: (reason?: unknown) => void;
  #bytes = 0;
  #closed = false;
  private constructor(
    primary: ByteSink,
    commit: () => Promise<void>,
    abort: (reason?: unknown) => void,
  ) {
    super();
    this.#primary = primary;
    this.#commit = commit;
    this.#abort = abort;
  }

  pointer() {
    return this.#bytes;
  }
  finalize() {
    return this.#commit();
  }
  abort(): this {
    this.#abort();
    return this;
  }
  pipe<T extends ByteSink>(destination: T, options?: { end?: boolean }): T {
    if (this.#closed) throw new Error('Workbook already finalized');
    if (
      !destination ||
      typeof destination.write !== 'function' ||
      typeof destination.end !== 'function' ||
      typeof destination.once !== 'function' ||
      typeof destination.removeListener !== 'function'
    )
      throw new TypeError('Expected a writable destination');
    if (destination !== this.#primary && !this.#copies.has(destination)) {
      if (this.#bytes) throw new Error('Archive output has already started');
      this.#copies.set(destination, {
        output: createOutput(destination, undefined, this.#abort),
        end: options?.end !== false,
      });
    }
    return destination;
  }
  unpipe(destination?: ByteSink): this {
    for (const [sink, copy] of this.#copies) {
      if (destination !== undefined && destination !== sink) continue;
      this.#copies.delete(sink);
      copy.output.detach();
    }
    return this;
  }

  /** @internal */
  static create(
    primary: ByteSink,
    commit: () => Promise<void>,
    abort: (reason?: unknown) => void,
    signal: AbortSignal,
  ) {
    const view = new WorkbookArchive(primary, commit, abort);
    const copies = view.#copies;
    return {
      view,
      write(chunk: Uint8Array) {
        view.#bytes += chunk.length;
        if (view.listenerCount('data')) view.emit('data', outputBytes(Uint8Array.from(chunk)));
        signal.throwIfAborted();
        if (!copies.size) return;
        return Promise.all(
          Array.from(copies.values(), ({ output }) =>
            output.write(outputBytes(Uint8Array.from(chunk))),
          ),
        );
      },
      part(part: Part, processed: number, total: number, store: boolean) {
        if (view.listenerCount('entry'))
          view.emit('entry', {
            name: part.name,
            type: 'file',
            sourceType: part.body instanceof Uint8Array ? 'buffer' : 'stream',
            store,
          });
        signal.throwIfAborted();
        if (view.listenerCount('progress'))
          view.emit('progress', {
            entries: { total, processed },
            fs: { totalBytes: 0, processedBytes: 0 },
          });
      },
      async finish() {
        view.#closed = true;
        await Promise.all(
          Array.from(copies.values(), ({ output, end }) =>
            end ? output.finish() : output.detach(),
          ),
        );
        copies.clear();
        signal.throwIfAborted();
        view.emit('finish');
        signal.throwIfAborted();
        view.emit('end');
      },
      fail(error: Error) {
        view.#closed = true;
        for (const { output } of copies.values()) output.abort(error);
        copies.clear();
        if (view.listenerCount('error')) view.emit('error', error);
      },
    };
  }
}
