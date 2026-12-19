import { PassThrough } from 'node:stream';
import { Workbook } from 'excelts';
import test from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { Budget, XlsxReadError } from '../dist/xlsx/reader/budget.js';
import { collectBytes, writeBytes } from '../dist/platform/streams.js';

test('collectBytes enforces input budget and closes a failed iterator', async () => {
  let closed = false;
  const source = {
    async *[Symbol.asyncIterator]() {
      try {
        yield Uint8Array.of(1, 2);
        yield Uint8Array.of(3);
      } finally {
        closed = true;
      }
    },
  };
  await assert.rejects(
    collectBytes(source, new Budget({ limits: { maxInputBytes: 2 } })),
    (error) => error instanceof XlsxReadError && error.limit === 'maxInputBytes',
  );
  assert.equal(closed, true);
});

test('collectBytes copies chunks and returns their concatenation', async () => {
  const chunk = Uint8Array.of(1, 2);
  const result = await collectBytes(
    (async function* () {
      yield chunk;
      yield Uint8Array.of(3);
    })(),
    new Budget(),
  );
  chunk[0] = 9;
  assert.deepEqual([...result], [1, 2, 3]);
});

test('writeBytes resolves on finish and rejects asynchronous stream errors', async () => {
  class Sink extends EventEmitter {
    write() {
      return true;
    }
    end() {
      queueMicrotask(() => this.emit('finish'));
    }
  }
  const sink = new Sink();
  await writeBytes(sink, Uint8Array.of(1));
  class Broken extends EventEmitter {
    write() {
      return true;
    }
    end() {
      queueMicrotask(() => this.emit('error', new Error('write failed')));
    }
  }
  await assert.rejects(writeBytes(new Broken(), Uint8Array.of(1)), /write failed/);
});

test(
  'buffered reads stop waiting for silent input without replacing existing sheets',
  { timeout: 1500 },
  async () => {
    const book = new Workbook();
    const sheet = book.addWorksheet('Keep');
    let returned = false;
    const stalled = {
      [Symbol.asyncIterator]() {
        return this;
      },
      next() {
        return new Promise(() => {});
      },
      return() {
        returned = true;
        return new Promise(() => {});
      },
    };
    await assert.rejects(book.xlsx.read(stalled, { limits: { timeoutMs: 25 } }), {
      code: 'LIMIT',
      limit: 'timeoutMs',
    });
    assert.equal(returned, true);
    assert.equal(book.getWorksheet(), sheet);
  },
);
test(
  'aborting a pending Node or web stream read releases its source',
  { timeout: 1500 },
  async () => {
    const book = new Workbook();
    for (const operation of ['read', 'parseSharedStrings']) {
      const node = new PassThrough();
      const stop = new AbortController();
      const reading = book.xlsx[operation](node, { signal: stop.signal });
      setImmediate(() => stop.abort());
      await assert.rejects(reading, { code: 'ABORTED' });
      assert.equal(node.destroyed, true);
      const cancel = new AbortController();
      let cancelled = false;
      const web = new ReadableStream({
        pull() {
          cancel.abort();
        },
        cancel() {
          cancelled = true;
        },
      });
      await assert.rejects(book.xlsx[operation](web, { signal: cancel.signal }), {
        code: 'ABORTED',
      });
      assert.equal(cancelled, true);
      assert.equal(web.locked, false);
    }
  },
);
