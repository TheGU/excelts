// A WritableStream in the shape of the Node sinks that the streaming writer drives.
import { ReaderEvents } from '#file';
import type { WebSink } from './streams.js';

export function webOutput(sink: WebSink) {
  // Throws for a locked stream, before any output.
  const writer = sink.getWriter();
  const events = new ReaderEvents();
  function fail(error: unknown) {
    if (output.destroyed) return;
    output.destroy(error);
    events.emit('error', error);
  }
  const output = {
    destroyed: false,
    writableEnded: false,
    write(chunk: Uint8Array) {
      // A copy, because a stream may keep or transfer what it takes.
      writer.write(new Uint8Array(chunk)).catch(fail);
      // The destination decides when more can follow.
      writer.ready.then(() => events.emit('drain'), fail);
      return false;
    },
    end() {
      output.writableEnded = true;
      writer.close().then(() => {
        writer.releaseLock();
        events.emit('finish');
      }, fail);
    },
    destroy(reason?: unknown) {
      if (output.destroyed) return;
      output.destroyed = true;
      // A stream that failed by itself refuses this.
      writer.abort(reason).catch(() => {});
      writer.releaseLock();
    },
    once(event: string, listener: (...args: unknown[]) => void) {
      events.once(event, listener);
    },
    removeListener(event: string, listener: (...args: unknown[]) => void) {
      events.removeListener(event, listener);
    },
  };
  // It can fail between two writes.
  writer.closed.catch(fail);
  return output;
}
