import { test } from 'node:test';
import assert from 'node:assert/strict';
import { getEventListeners } from 'node:events';
import { PassThrough } from 'node:stream';
import { Workbook } from '@thegu/excelts';

test(
  'CSV abort interrupts a pending Node read and never attaches the staged sheet',
  { timeout: 1500 },
  async (t) => {
    const book = new Workbook();
    const keep = book.addWorksheet('Keep');
    const controller = new AbortController();
    const source = new PassThrough();
    t.after(() => source.destroy());
    const reason = new Error('cancel my input');
    const reading = book.csv.read(source, { signal: controller.signal });
    source.write('a,b\n');
    setImmediate(() => controller.abort(reason));
    await assert.rejects(reading, (error) => error === reason);
    assert.equal(source.destroyed, true);
    assert.deepEqual(book.worksheets, [keep]);
    assert.deepEqual(getEventListeners(controller.signal, 'abort'), []);
  },
);

test(
  'CSV cancellation releases a web stream lock without waiting for its cancel hook',
  { timeout: 1500 },
  async () => {
    const controller = new AbortController();
    const reason = new Error('stop reading');
    let cancelled = false;
    const source = new ReadableStream({
      pull() {
        controller.abort(reason);
      },
      cancel() {
        cancelled = true;
        return new Promise(() => {});
      },
    });
    await assert.rejects(
      new Workbook().csv.read(source, { signal: controller.signal }),
      (error) => error === reason,
    );
    assert.equal(cancelled, true);
    assert.equal(source.locked, false);
  },
);

test(
  'CSV cancellation requests return even if next and return never settle',
  { timeout: 1500 },
  async () => {
    const controller = new AbortController();
    let returned = 0;
    const input = {
      [Symbol.asyncIterator]() {
        return this;
      },
      next() {
        controller.abort();
        return new Promise(() => {});
      },
      return() {
        returned++;
        return new Promise(() => {});
      },
    };
    await assert.rejects(new Workbook().csv.read(input, { signal: controller.signal }), {
      name: 'AbortError',
    });
    assert.equal(returned, 1);
  },
);

test('CSV signal listeners are removed on success, early return and malformed input', async () => {
  const controller = new AbortController();
  const signal = controller.signal;
  const book = new Workbook();
  for (const [value, maxRows] of [
    ['1,2\n3,4', 0],
    ['1,2\n3,4', 1],
    ['"unfinished', 0],
  ]) {
    let closed = false;
    const input = async function* () {
      try {
        yield* value;
      } finally {
        closed = true;
      }
    };
    const reading = book.csv.read(input(), { signal, parserOptions: { maxRows } });
    if (value.startsWith('"')) await assert.rejects(reading, SyntaxError);
    else assert.equal((await reading).rowCount, maxRows || 2);
    assert.equal(closed, true);
    assert.deepEqual(getEventListeners(signal, 'abort'), []);
  }
  assert.equal(book.worksheets.length, 2);
});

test('CSV abort in a mapping callback stops further fields in the same chunk', async () => {
  const controller = new AbortController();
  const book = new Workbook();
  const seen = [];
  await assert.rejects(
    book.csv.read(
      (async function* () {
        yield '1,2\n3,4';
      })(),
      {
        signal: controller.signal,
        map(value) {
          seen.push(value);
          controller.abort();
          return value;
        },
      },
    ),
    { name: 'AbortError' },
  );
  assert.deepEqual(seen, ['1']);
  assert.equal(book.worksheets.length, 0);
});

test('an iterator that aborts and throws in next cannot mask the signal reason', async () => {
  const controller = new AbortController();
  const reason = new Error('cancelled inside next');
  const input = {
    [Symbol.asyncIterator]() {
      return this;
    },
    next() {
      controller.abort(reason);
      throw new Error('source failure');
    },
    return() {
      throw new Error('close failure');
    },
  };
  await assert.rejects(
    new Workbook().csv.read(input, { signal: controller.signal }),
    (error) => error === reason,
  );
  assert.deepEqual(getEventListeners(controller.signal, 'abort'), []);
});

test('pre-aborted imports leave Node streams untouched and do not try to open a filename', async (t) => {
  const book = new Workbook();
  const source = new PassThrough();
  t.after(() => source.destroy());
  const reason = new Error('cancel before open');
  const signal = AbortSignal.abort(reason);
  await assert.rejects(book.csv.read(source, { signal }), (error) => error === reason);
  assert.equal(source.destroyed, false);
  await assert.rejects(
    book.csv.readFile('does-not-exist.csv', { signal }),
    (error) => error === reason,
  );
  assert.equal(book.worksheets.length, 0);
});
