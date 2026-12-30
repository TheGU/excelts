// The streaming writer with a WritableStream, in Node and from the browser script.
import assert from 'node:assert/strict';
import test from 'node:test';
import * as ExcelTS from '@thegu/excelts';
import { browserScript } from './browser-vm.mjs';

const browser = browserScript('dist/excelts.min.js').api;
const platforms = [
  ['node', ExcelTS],
  ['browser', browser],
];
const load = async (bytes) => new ExcelTS.Workbook().xlsx.load(bytes);
const tick = () => new Promise((resolve) => setTimeout(resolve, 1));
// The script of the other realm wraps an error of this one, which fails instanceof there.
const is = (expected) => (error) => error === expected || error.cause === expected;
function collector(overrides = {}) {
  const chunks = [];
  const state = { closed: false, reason: undefined };
  const stream = new WritableStream({
    write: (chunk) => void chunks.push(chunk),
    close: () => void (state.closed = true),
    abort: (reason) => void (state.reason = reason),
    ...overrides,
  });
  return { stream, chunks, state, bytes: () => Buffer.concat(chunks) };
}
function fill(writer, rows, name = 'Data') {
  const sheet = writer.addWorksheet(name);
  for (let row = 1; row <= rows; row++) sheet.addRow([row, `${name} ${row}`]).commit();
  return sheet;
}
async function check(bytes, rows, names = ['Data']) {
  const book = await load(bytes);
  for (const name of names) {
    const sheet = book.getWorksheet(name);
    assert.equal(sheet.rowCount, rows);
    assert.equal(sheet.getCell(rows, 2).value, `${name} ${rows}`);
  }
}

for (const [platform, api] of platforms) {
  const create = (stream, options) => new api.stream.xlsx.WorkbookWriter({ stream, ...options });

  test(`${platform} writes to a WritableStream and closes it`, async () => {
    for (const options of [
      {},
      { useSharedStrings: true, useStyles: true },
      { zip: { store: true } },
      { zip: { zlib: { level: 9 } } },
    ]) {
      const out = collector();
      const writer = create(out.stream, options);
      // Two sheets with interleaved rows. The second waits for the first.
      const first = writer.addWorksheet('Data');
      const second = writer.addWorksheet('Later');
      for (let row = 1; row <= 3000; row++) {
        first.addRow([row, `Data ${row}`]).commit();
        second.addRow([row, `Later ${row}`]).commit();
        if (row % 1000 === 0) await tick();
      }
      await first.commit();
      await second.commit();
      await writer.commit();
      assert.equal(out.state.closed, true);
      assert.equal(out.stream.locked, false);
      await check(out.bytes(), 3000, ['Data', 'Later']);
    }
  });

  test(`${platform} sends rows before the workbook commit and waits for the destination`, async () => {
    const out = [];
    let open;
    const gate = new Promise((resolve) => (open = resolve));
    const stream = new WritableStream({
      async write(chunk) {
        out.push(chunk);
        await gate;
      },
    });
    const writer = create(stream, { zip: { store: true } });
    fill(writer, 5000);
    for (let i = 0; i < 20; i++) await tick();
    // One chunk is with the destination and nothing follows until it is done.
    assert.equal(out.length, 1);
    let done = false;
    const committed = writer.commit().then(() => (done = true));
    await tick();
    assert.equal(done, false);
    open();
    await committed;
    await check(Buffer.concat(out), 5000);
  });

  test(`${platform} takes a TransformStream with a Response`, async () => {
    const { readable, writable } = new TransformStream();
    const response = new Response(readable).arrayBuffer();
    const writer = create(writable);
    fill(writer, 2000);
    await writer.commit();
    await check(new Uint8Array(await response), 2000);
  });

  test(`${platform} stops on a failed destination`, async () => {
    const failure = new Error('disk full');
    for (const overrides of [
      {
        write() {
          throw failure;
        },
      },
      {
        close() {
          throw failure;
        },
      },
      { start: (controller) => controller.error(failure) },
    ]) {
      const writer = create(collector(overrides).stream);
      fill(writer, 10);
      await assert.rejects(writer.commit(), is(failure));
    }
  });

  test(`${platform} aborts the stream with the reason`, async () => {
    for (const stop of ['abort', 'signal']) {
      const out = collector();
      const controller = new AbortController();
      const writer = create(out.stream, { signal: controller.signal });
      fill(writer, 10);
      await tick();
      const reason = new Error(stop);
      if (stop === 'abort') writer.abort(reason);
      else controller.abort(reason);
      await assert.rejects(writer.commit(), is(reason));
      await tick();
      assert.ok(is(reason)(out.state.reason));
      assert.equal(out.state.closed, false);
      assert.equal(out.stream.locked, false);
    }
  });

  test(`${platform} takes no locked stream`, () => {
    const out = collector();
    out.stream.getWriter();
    assert.throws(() => create(out.stream), { name: 'TypeError' });
  });
}

test('the Node writer gives the same parts to both kinds of destination', async () => {
  const parts = async (api) => {
    const out = collector();
    const writer = new api.stream.xlsx.WorkbookWriter({
      stream: out.stream,
      created: new Date(0),
      modified: new Date(0),
    });
    fill(writer, 100);
    await writer.commit();
    return (await load(out.bytes())).model;
  };
  assert.deepEqual(await parts(browser), await parts(ExcelTS));
});

test('the browser writer keeps the worksheet window and takes fragments', async () => {
  const out = collector();
  const writer = new browser.stream.xlsx.WorkbookWriter({ stream: out.stream });
  const sheet = writer.addWorksheet('Data');
  sheet.stream.cork();
  for (let row = 1; row <= 4000; row++) sheet.addRow([row, `Data ${row}`]).commit();
  // More than one block of 64 KiB waits while corked.
  const copy = sheet.stream.toBuffer();
  assert.ok(copy.length > 3 * 65536);
  const read = [];
  for (let chunk; (chunk = sheet.stream.read(50000)).length;) read.push(chunk);
  assert.equal(Buffer.compare(Buffer.concat(read), Buffer.from(copy)), 0);
  sheet.stream.uncork();
  await sheet.stream.write(
    '<row r="4001"><c r="A4001"><v>1</v></c><c r="B4001" t="str"><v>Data 4001</v></c></row>',
  );
  await writer.commit();
  await check(out.bytes(), 4001);
});

test('the browser writer says what needs Node', async () => {
  const create = (options) => () => new browser.stream.xlsx.WorkbookWriter(options);
  assert.throws(create({}), { name: 'TypeError', message: /WritableStream/ });
  assert.throws(create(), { name: 'TypeError', message: /WritableStream/ });
  assert.throws(create({ filename: 'report.xlsx' }), { name: 'TypeError', message: /Node/ });
  const nodeSink = { write() {}, end() {}, once() {}, removeListener() {} };
  assert.throws(create({ stream: nodeSink }), /require Node/);
  const writer = create({ stream: collector().stream })();
  const sheet = writer.addWorksheet('Data');
  assert.throws(() => sheet.stream.pipe(nodeSink), /require Node/);
  writer.abort();
  const tuned = create({ stream: collector().stream, zip: { zlib: { memLevel: 9 } } })();
  fill(tuned, 1);
  await assert.rejects(tuned.commit(), /zip level and store/);
});
