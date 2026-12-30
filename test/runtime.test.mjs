import assert from 'node:assert/strict';
import test from 'node:test';
import ExcelTS, { ModelContainer, Workbook, config } from '@thegu/excelts';
import { Readable } from 'node:stream';

function report() {
  const book = new Workbook();
  book.addWorksheet('Report').addRow(['item', 42]);
  return book;
}
test('Node exports real buffers and accepts exact ArrayBuffer input for images and workbooks', async () => {
  const book = report();
  const input = new Uint8Array([71, 73, 70, 56, 57, 97]);
  const id = book.addImage({ extension: 'gif', buffer: input.buffer });
  assert.equal(book.getImage(id).buffer, input.buffer);
  input[4] = 55;
  assert.equal(new Uint8Array(book.getImage(id).buffer)[4], 55);
  const bytes = await book.xlsx.writeBuffer();
  assert.ok(Buffer.isBuffer(bytes));
  assert.equal(bytes.buffer.byteLength, bytes.byteLength);
  const result = await new Workbook().xlsx.load(bytes.buffer);
  assert.equal(result.getWorksheet().getCell('B1').value, 42);
  assert.deepEqual(result.getImage(id).buffer, input);
  const csv = await book.csv.writeBuffer();
  assert.ok(Buffer.isBuffer(csv));
  assert.equal(csv.toString('utf8'), 'item,42');
});
test('model container reads and writes the current plain model through a stable adapter', async () => {
  const model = report().model;
  const container = new ModelContainer(model);
  assert.equal(ExcelTS.ModelContainer, ModelContainer);
  assert.equal(container.model, model);
  const xlsx = container.xlsx;
  model.worksheets[0].rows[0].cells[1].value = 55;
  const bytes = await xlsx.writeBuffer();
  assert.equal(container.xlsx, xlsx);
  const target = new ModelContainer();
  assert.equal(target.model, undefined);
  await assert.rejects(target.xlsx.writeBuffer());
  assert.equal(await target.xlsx.load(bytes), target);
  assert.equal(target.model.worksheets[0].rows[0].cells[1].value, 55);
  const original = target.model;
  await assert.rejects(target.xlsx.load(Uint8Array.of(1)));
  assert.equal(target.model, original);
  assert.equal(await target.xlsx.read(Readable.from([bytes])), target);
  assert.throws(() => target.xlsx.createInputStream(), /deprecated/);
});
test('promise configuration adapts settled values and rejections without changing native globals', async () => {
  class Custom extends Promise {}
  const b = report();
  assert.equal(config, ExcelTS.config);
  assert.throws(() => config.setValue('unknown', Custom));
  assert.throws(() => config.setValue('promise', {}));
  config.setValue('promise', Custom);
  try {
    const bytes = b.xlsx.writeBuffer();
    assert.ok(bytes instanceof Custom);
    const read = new Workbook().xlsx.load(await bytes);
    assert.ok(read instanceof Custom);
    const loaded = await read;
    const csv = loaded.csv.writeBuffer();
    assert.ok(csv instanceof Custom);
    assert.equal((await csv).toString(), 'item,42');
    const invalid = b.xlsx.load(new Uint8Array());
    assert.ok(invalid instanceof Custom);
    await assert.rejects(invalid);
    const model = new ModelContainer(b.model);
    assert.ok(model.xlsx.writeBuffer() instanceof Custom);
    const protect = b.getWorksheet().protect('test', { spinCount: 1 });
    assert.ok(protect instanceof Custom);
    await protect;
    const writer = new ExcelTS.stream.xlsx.WorkbookWriter();
    writer.addWorksheet().addRow([1]).commit();
    const commit = writer.commit();
    assert.ok(commit instanceof Custom);
    assert.equal(writer.commit(), commit);
    await commit;
    const reader = new ExcelTS.stream.xlsx.WorkbookReader(Readable.from([writer.stream.read()]));
    const result = reader.read();
    assert.ok(result instanceof Custom);
    await result;
  } finally {
    config.setValue('promise', Promise);
  }
  assert.equal(b.xlsx.writeBuffer() instanceof Custom, false);
});
test('deprecated and runtime-only aliases preserve upstream cell text and sheet formatting', async () => {
  const b = report(),
    s = b.getWorksheet(),
    cell = s.getCell('A1');
  cell.value = '<>&"\'\x60/';
  assert.equal(cell.html, '&lt;&gt;&amp;&quot;&apos;`/');
  s.tabColor = { argb: 'FFCC0011' };
  assert.deepEqual(s.tabColor, s.properties.tabColor);
  const copy = await new Workbook().xlsx.load(await b.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().tabColor.argb, 'FFCC0011');
  s.tabColor = undefined;
  assert.equal(s.properties.tabColor, undefined);
  assert.throws(() => b.xlsx.createInputStream(), /deprecated/);
});
test('null row input clears keyed rows and returned arrays are editable copies', () => {
  const sheet = report().getWorksheet();
  sheet.getColumn(1).key = 'id';
  const values = sheet.getSheetValues();
  values[1].push('detached');
  assert.equal(sheet.getRow(1).cellCount, 2);
  sheet.getRow(1).values = null;
  assert.equal(sheet.getRow(1).actualCellCount, 0);
  assert.deepEqual(sheet.addRow(null).values, []);
  assert.deepEqual(sheet.addRow(undefined).values, []);
});

test('adapter owner links stay bound to the original workbook without creating JSON cycles', async () => {
  const book = report();
  const { xlsx, csv } = book;
  const container = new ModelContainer(book.model);
  assert.equal(xlsx.workbook, book);
  assert.equal(csv.workbook, book);
  assert.equal(csv.worksheet, null);
  assert.equal(container.xlsx.workbook, container);
  for (const adapter of [csv, xlsx, container.xlsx]) {
    assert.doesNotThrow(() => JSON.stringify(adapter));
    assert.throws(() => {
      adapter.workbook = new Workbook();
    }, TypeError);
  }
  assert.throws(() => {
    csv.worksheet = book.getWorksheet();
  }, TypeError);
  await csv.read(Readable.from(['a,1']), { sheetName: 'Imported' });
  assert.equal(csv.worksheet, null);
  await xlsx.load(await container.xlsx.writeBuffer());
  assert.equal(book.xlsx, xlsx);
  assert.equal(csv.workbook.getWorksheet().getCell('B1').value, 42);
  await assert.rejects(container.xlsx.load(Uint8Array.of(0)));
  assert.equal(container.xlsx.workbook, container);
});
