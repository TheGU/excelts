import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';
import { metadataFirst } from './reader-fixture.mjs';

const instant = new Date('2024-01-02T03:04:05.000Z');
function fixture(date1904) {
  const book = new Workbook();
  const options = { date1904: !date1904 };
  book.properties = options;
  options.date1904 = date1904;
  book.addWorksheet('Dates').addRow([instant]);
  assert.equal(book.properties, options);
  return book;
}

test('model replacement and XLSX load detach a caller-owned calendar only after validation', async () => {
  const source = fixture(true);
  const target = fixture(false);
  const assigned = Object.freeze(target.properties);
  await assert.rejects(target.xlsx.load(new Uint8Array()));
  assert.equal(target.properties, assigned);
  target.model = source.model;
  assert.deepEqual(target.properties, { date1904: true });
  assert.notEqual(target.properties, source.properties);
  assert.notEqual(target.properties, assigned);
  const previous = Object.freeze(target.properties);
  await target.xlsx.load(await fixture(false).xlsx.writeBuffer());
  assert.deepEqual(target.properties, { date1904: false });
  assert.equal(previous.date1904, true);
  assert.deepEqual(target.getWorksheet(1).getCell('A1').value, instant);
});

test('reusing a reader replaces its properties without changing earlier calendars', async () => {
  const bytes = async (enabled) =>
    Readable.from([metadataFirst(await fixture(enabled).xlsx.writeBuffer())]);
  const reader = new stream.xlsx.WorkbookReader(await bytes(true), { styles: 'cache' });
  const assigned = Object.freeze({ date1904: false });
  reader.properties = assigned;
  const values = [];
  reader.on('worksheet', (sheet) => sheet.on('row', (row) => values.push(row.getCell(1).value)));
  await reader.read();
  const previous = reader.properties;
  assert.equal(previous.date1904, true);
  assert.notEqual(previous, assigned);
  await reader.read(await bytes(false));
  assert.deepEqual(values, [instant, instant]);
  assert.equal(reader.properties.date1904, false);
  assert.equal(previous.date1904, true);
});

test('streaming writers accept a replacement calendar before sheet creation and reject late changes', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  writer.properties = { date1904: true };
  writer.addWorksheet('Dates').addRow([instant]).commit();
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.properties.date1904, true);
  assert.deepEqual(copy.getWorksheet(1).getCell('A1').value, instant);
  const late = new stream.xlsx.WorkbookWriter();
  const row = late.addWorksheet('Dates').addRow([instant]);
  late.properties = { date1904: true };
  assert.throws(() => row.commit(), /date system/);
  await assert.rejects(late.commit());
});

test('calendar changes while commit awaits startup cannot silently shift dates by 1462 days', async () => {
  for (const replace of [true, false]) {
    const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
    writer.addWorksheet('Dates').addRow([instant]).commit();
    const pending = writer.commit();
    if (replace) writer.properties = { date1904: true };
    else writer.properties.date1904 = true;
    await assert.rejects(pending, /date system/);
    assert.equal(writer.zip.pointer(), 0);
  }
});
