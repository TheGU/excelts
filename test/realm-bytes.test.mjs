import assert from 'node:assert/strict';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import { Workbook, stream } from '@thegu/excelts';
import { browserScript } from './browser-vm.mjs';

const ForeignBytes = runInNewContext('Uint8Array');
const gif = Buffer.from('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==', 'base64');
function subview(data) {
  const padded = new ForeignBytes(data.length + 8).fill(99);
  padded.set(data, 4);
  return padded.subarray(4, -4);
}
async function* chunks(...parts) {
  yield* parts;
}
async function sample() {
  const source = new Workbook();
  source.addWorksheet('Report').addRow(['梅', 42]);
  return source.xlsx.writeBuffer();
}

test('foreign XLSX buffers and subviews copy exactly the visible bytes before an async load', async () => {
  const data = await sample();
  for (const input of [subview(data), new ForeignBytes(data).buffer]) {
    assert.equal(input instanceof Uint8Array, false);
    assert.equal(input instanceof ArrayBuffer, false);
    const result = new Workbook().xlsx.load(input, { limits: { maxInputBytes: data.length } });
    if (ArrayBuffer.isView(input)) input.fill(0);
    else new ForeignBytes(input).fill(0);
    assert.equal((await result).getWorksheet().getCell('A1').value, '梅');
  }
});

test('foreign byte views work across document and streaming readers', async () => {
  const data = await sample();
  const split = () => chunks(subview(data.subarray(0, 21)), subview(data.subarray(21)));
  const book = await new Workbook().xlsx.read(split(), { limits: { maxInputBytes: data.length } });
  assert.equal(book.getWorksheet().getCell('A1').value, '梅');
  const rows = [];
  for await (const sheet of new stream.xlsx.WorkbookReader(split()))
    for await (const row of sheet) rows.push(row.getCell(2).value);
  assert.deepEqual(rows, [42]);
});

test('foreign CSV and worksheet XML views can split a UTF-8 character', async () => {
  const data = Buffer.from('梅,42');
  const parts = () => chunks(subview(data.subarray(0, 1)), subview(data.subarray(1)));
  const output = await new Workbook().csv.read(parts(), { maxInputBytes: data.length });
  assert.deepEqual(output.getRow(1).values, [, '梅', 42]);
  await assert.rejects(
    new Workbook().csv.read(parts(), { maxInputBytes: data.length - 1 }),
    /byte limit/i,
  );
  const book = new stream.xlsx.WorkbookWriter();
  const tab = book.addWorksheet();
  const xml = Buffer.from('<row r="1"><c r="B1" t="inlineStr"><is><t>梅</t></is></c></row>');
  const cut = xml.indexOf('梅') + 1;
  await tab.stream.write(subview(xml.subarray(0, cut)));
  await tab.stream.write(new ForeignBytes(xml.subarray(cut)).buffer);
  await book.commit();
  const copy = await new Workbook().xlsx.load(book.stream.read());
  assert.equal(copy.getWorksheet().getCell('B1').value, '梅');
});

test('foreign image bytes keep their registration, buffer kind and shared model identity', async () => {
  for (const input of [subview(gif), new ForeignBytes(gif).buffer]) {
    const book = new Workbook();
    const sheet = book.addWorksheet();
    for (const range of ['B2:C3', 'F2:G3']) {
      const id = book.addImage({ extension: 'gif', buffer: input });
      assert.equal(book.getImage(id).buffer, input);
      sheet.addImage(id, range);
    }
    const model = book.model;
    assert.equal(model.media[0].buffer, model.media[1].buffer);
    assert.notEqual(model.media[0].buffer, input);
    assert.equal(model.media[0].buffer instanceof Uint8Array, ArrayBuffer.isView(input));
    assert.equal(model.media[0].buffer instanceof ArrayBuffer, !ArrayBuffer.isView(input));
    if (ArrayBuffer.isView(input)) input.fill(0);
    else new ForeignBytes(input).fill(0);
    const copy = new Workbook();
    copy.model = model;
    assert.equal(copy.getImage(0).buffer, copy.getImage(1).buffer);
    assert.notEqual(copy.getImage(0).buffer, model.media[0].buffer);
    const result = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    assert.deepEqual(Buffer.from(result.getImage(0).buffer), gif);
  }
});

test('the browser bundle restores images cloned by a host structuredClone', async () => {
  const { api, Bytes } = browserScript('./dist/excelts.js');
  const book = new api.Workbook();
  const sheet = book.addWorksheet();
  sheet.addImage(book.addImage({ extension: 'gif', buffer: new Bytes(gif) }), 'B2:C3');
  const copy = new api.Workbook();
  copy.model = book.model;
  assert.ok(copy.getImage(0).buffer instanceof Bytes);
  assert.deepEqual(Buffer.from(copy.getImage(0).buffer), gif);
  const host = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.deepEqual(Buffer.from(host.getImage(0).buffer), gif);
});

test('a byte input must have the requested native type, including across contexts', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Kept');
  const fakes = [
    null,
    {},
    Object.create(Uint8Array.prototype),
    Object.create(ArrayBuffer.prototype),
    { [Symbol.toStringTag]: 'Uint8Array', length: 1, byteLength: 1, 0: 65 },
    ...runInNewContext(
      '[new Uint8ClampedArray(5),new Uint16Array(1),new DataView(new ArrayBuffer(3)),new Int8Array(2)]',
    ),
  ];
  const misleading = runInNewContext('new Uint16Array(2)');
  Object.defineProperty(misleading, Symbol.toStringTag, { value: 'Uint8Array' });
  for (const input of [...fakes, misleading]) {
    await assert.rejects(book.xlsx.load(input), TypeError);
    assert.throws(() => book.addImage({ extension: 'gif', buffer: input }), TypeError);
    await assert.rejects(book.xlsx.read(chunks(input)), TypeError);
    await assert.rejects(book.csv.read(chunks(input)), TypeError);
  }
  await assert.rejects(book.xlsx.read(chunks(new ForeignBytes(2).buffer)), TypeError);
  await assert.rejects(book.csv.read(chunks(new ForeignBytes(2).buffer)), TypeError);
  assert.equal(book.getWorksheet(), original);
  assert.equal(book.media.length, 0);
});

test('byte budgets and visible ranges use native lengths even with shadowed properties', async () => {
  const data = await sample();
  for (const input of [subview(data), new ForeignBytes(data).buffer]) {
    Object.defineProperty(input, 'byteLength', { value: 1 });
    Object.defineProperty(input, 'length', { value: 1 });
    Object.defineProperty(input, 'byteOffset', { value: 0 });
    Object.defineProperty(input, 'buffer', {
      get() {
        throw Error('shadowed buffer');
      },
    });
    Object.defineProperty(input, 'slice', {
      get() {
        throw Error('shadowed slice');
      },
    });
    const limited = { limits: { maxInputBytes: 8 } };
    await assert.rejects(
      new Workbook().xlsx.load(input, limited),
      (e) => e.limit === 'maxInputBytes',
    );
    const copy = await new Workbook().xlsx.load(input);
    assert.equal(copy.getWorksheet().getCell('B1').value, 42);
    if (ArrayBuffer.isView(input)) {
      await assert.rejects(
        new Workbook().xlsx.read(chunks(input), limited),
        (e) => e.limit === 'maxInputBytes',
      );
      await assert.rejects(
        new Workbook().csv.read(chunks(input), { maxInputBytes: 8 }),
        /byte limit/i,
      );
    }
  }
});
