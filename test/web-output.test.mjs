import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { browserScript } from './browser-vm.mjs';

function collector(overrides = {}) {
  const chunks = [];
  const log = [];
  const stream = new WritableStream({
    write(chunk) {
      log.push('write');
      chunks.push(chunk);
    },
    close: () => void log.push('close'),
    abort: (reason) => void log.push(['abort', reason]),
    ...overrides,
  });
  return { stream, chunks, log, bytes: () => Buffer.concat(chunks) };
}
function source(api = { Workbook }) {
  const book = new api.Workbook();
  book.addWorksheet('Items').addRow(['Tea', 3]);
  return book;
}
const value = async (bytes) =>
  (await new Workbook().xlsx.load(bytes)).getWorksheet('Items').getCell('B1').value;

test('xlsx.write sends the file to a WritableStream and closes it', async () => {
  const out = collector();
  await source().xlsx.write(out.stream);
  assert.equal(out.log.at(-1), 'close');
  assert.equal(await value(out.bytes()), 3);
});

test('csv.write sends the text to a WritableStream and closes it', async () => {
  const out = collector();
  await source().csv.write(out.stream);
  assert.equal(out.bytes().toString(), 'Tea,3');
  assert.equal(out.log.at(-1), 'close');
});

test('the promise waits for backpressure and for the close', async () => {
  let open;
  const closed = new Promise((resolve) => {
    open = resolve;
  });
  let done = false;
  const out = collector({ close: () => closed });
  const written = source()
    .xlsx.write(out.stream)
    .then(() => {
      done = true;
    });
  await new Promise((resolve) => setTimeout(resolve, 100));
  assert.equal(out.chunks.length, 1);
  assert.equal(done, false);
  open();
  await written;
});

test('a locked stream fails before any work', async () => {
  for (const format of ['xlsx', 'csv']) {
    const out = collector();
    const writer = out.stream.getWriter();
    // Preparation would fail with another message for a workbook without sheets.
    await assert.rejects(new Workbook()[format].write(out.stream), TypeError);
    writer.releaseLock();
    assert.deepEqual(out.log, []);
  }
});

test('a workbook that cannot be written aborts the stream with its error', async () => {
  const out = collector();
  const error = await new Workbook().xlsx.write(out.stream).then(assert.fail, (error) => error);
  assert.deepEqual(out.log, [['abort', error]]);
  assert.equal(out.stream.locked, false);
});

test('a failing destination rejects', async () => {
  const failure = new Error('disk full');
  for (const part of ['write', 'close']) {
    const out = collector({
      [part]() {
        throw failure;
      },
    });
    await assert.rejects(source().xlsx.write(out.stream), failure);
  }
  const out = collector({ start: (controller) => controller.error(failure) });
  await assert.rejects(source().csv.write(out.stream), failure);
});

test('a WritableStream of another realm and the browser script work', async () => {
  // A stream that fails instanceof, as one from a frame does.
  const inner = collector();
  const foreign = { getWriter: () => inner.stream.getWriter() };
  assert.ok(!(foreign instanceof WritableStream));
  await source().xlsx.write(foreign);
  assert.equal(await value(inner.bytes()), 3);

  const { api } = browserScript('dist/excelts.min.js');
  const out = collector();
  await source(api).xlsx.write(out.stream);
  assert.equal(await value(out.bytes()), 3);
});
