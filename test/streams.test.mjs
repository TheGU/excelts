import { PassThrough, Readable, Stream, Writable } from 'node:stream';
import { Workbook } from '@thegu/excelts';
import test from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { Budget, XlsxReadError } from '../lib/xlsx/reader/budget.js';
import { collectBytes, writeBytes } from '../lib/platform/streams.js';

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

test('a timeout before the first read leaves the input unopened', async (t) => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Keep');
  // The budget starts at zero. Its first checkpoint is already too late.
  t.mock.method(performance, 'now', () => 25).mock.mockImplementationOnce(() => 0);
  let opened = false;
  const source = {
    [Symbol.asyncIterator]() {
      opened = true;
      throw new Error('Unexpected iterator creation');
    },
  };
  await assert.rejects(book.xlsx.read(source, { limits: { timeoutMs: 25 } }), {
    code: 'LIMIT',
    limit: 'timeoutMs',
  });
  assert.equal(opened, false);
  assert.equal(book.getWorksheet(), sheet);
});

test(
  'buffered reads stop waiting for silent input without replacing existing sheets',
  { timeout: 1500 },
  async (t) => {
    const book = new Workbook();
    const sheet = book.addWorksheet('Keep');
    // Keep the deadline in the future until the iterator is actually open.
    let elapsed = 0;
    t.mock.method(performance, 'now', () => elapsed);
    let returned = 0;
    const stalled = {
      [Symbol.asyncIterator]() {
        return this;
      },
      next() {
        elapsed = 25;
        return new Promise(() => {});
      },
      return() {
        returned++;
        return new Promise(() => {});
      },
    };
    await assert.rejects(book.xlsx.read(stalled, { limits: { timeoutMs: 25 } }), {
      code: 'LIMIT',
      limit: 'timeoutMs',
    });
    assert.equal(returned, 1);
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

test('buffered adapters reject the wrong stream direction before reading or formatting', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Keep');
  sheet.addRow([42]);
  const input = Readable.from(['unused']);
  const output = new Writable({
    write(_chunk, _encoding, done) {
      done();
    },
  });
  const base = new Stream();
  let formatted = false;
  for (const adapter of [book.xlsx, book.csv]) {
    for (const source of [output, base, { [Symbol.asyncIterator]: null }]) {
      await assert.rejects(adapter.read(source), {
        name: 'TypeError',
        message: /readable stream/i,
      });
    }
    for (const destination of [
      input,
      base,
      Object.assign(new Stream(), { write() {}, end: null }),
    ]) {
      const before = destination
        .eventNames()
        .map((name) => [name, destination.listenerCount(name)]);
      await assert.rejects(
        adapter.write(destination, {
          map(value) {
            formatted = true;
            return value;
          },
        }),
        { name: 'TypeError', message: /writable stream/i },
      );
      assert.deepEqual(
        destination.eventNames().map((name) => [name, destination.listenerCount(name)]),
        before,
      );
    }
    assert.deepEqual(book.worksheets, [sheet]);
    assert.equal(sheet.getCell('A1').value, 42);
    assert.equal(input.readableDidRead, false);
    assert.equal(output.writableEnded, false);
    assert.equal(formatted, false);
  }
  input.destroy();
  output.destroy();
});

test('input stream validation opens a custom iterator exactly once with its receiver', async () => {
  const book = new Workbook();
  let reads = 0;
  const source = {
    get [Symbol.asyncIterator]() {
      reads++;
      return async function* () {
        assert.equal(this, source);
        yield 'Name,Amount\nPencil,12';
      };
    },
  };
  const sheet = await book.csv.read(source);
  assert.equal(reads, 1);
  assert.equal(sheet.getCell('B2').value, 12);
});
