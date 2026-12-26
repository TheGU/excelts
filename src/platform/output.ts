// The lifecycle of an output of the streaming writer, for every platform.
import { outputClosed, type ByteSink, type ObservedSink } from './streams.js';
import type { webOutput } from './web-output.js';

/** Observe errors from construction through finish, including between writes. */
export function observeOutput(
  target: ObservedSink,
  onFailure: (reason: Error) => void,
  web?: ReturnType<typeof webOutput>,
) {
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
    stream: target as ByteSink,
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
      // A web stream passes the reason on. A Node stream would emit it as an error.
      if (web) web.destroy(reason);
      else target.destroy?.();
    },
  };
}
