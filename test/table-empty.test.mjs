import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { buffer } from 'node:stream/consumers';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8 } from 'fflate';

// An Excel table always covers at least one data row. ExcelJS 4.4.0 writes a
// header-only range for a table without rows, and Excel then repairs the file.
const columns = () => [{ name: 'Item' }, { name: 'Qty', totalsRowFunction: 'sum' }];
const create = (options = {}) => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const table = sheet.addTable({
    name: 'Stock',
    ref: 'B2',
    columns: columns(),
    rows: [],
    ...options,
  });
  return { book, sheet, table };
};
const part = async (book) => {
  const bytes = await book.xlsx.writeBuffer();
  return { bytes, xml: strFromU8(unzipSync(new Uint8Array(bytes))['xl/tables/table1.xml']) };
};
const load = async (bytes) => {
  const book = new Workbook();
  await book.xlsx.load(bytes);
  const sheet = book.getWorksheet('Data');
  return { book, sheet, table: sheet.getTable('Stock') };
};
const values = (sheet, ...refs) => refs.map((ref) => sheet.getCell(ref).value);

for (const [options, ref, filter] of [
  [{}, 'B2:C3', 'B2:C3'],
  [{ totalsRow: true }, 'B2:C4', 'B2:C3'],
  [{ headerRow: false }, 'B2:C2', undefined],
  [{ headerRow: false, totalsRow: true }, 'B2:C3', undefined],
]) {
  test(`a table without rows covers one blank row (${JSON.stringify(options)})`, async () => {
    const first = await part(create(options).book);
    assert.match(first.xml, new RegExp(`<table [^>]* ref="${ref}" insertRow="1"`));
    if (filter) assert.match(first.xml, new RegExp(`<autoFilter ref="${filter}"`));
    const loaded = await load(first.bytes);
    assert.deepEqual(loaded.table.rows, []);
    assert.equal((await part(loaded.book)).xml, first.xml);
    const copy = new Workbook();
    copy.model = loaded.book.model;
    assert.equal((await part(copy)).xml, first.xml);
    // The first added row fills the blank row.
    loaded.table.addRow(['a', 1]);
    loaded.table.commit();
    const row = 2 + Number(options.headerRow !== false);
    assert.deepEqual(values(loaded.sheet, `B${row}`, `C${row}`), ['a', 1]);
    assert.doesNotMatch((await part(loaded.book)).xml, /insertRow/);
  });
}

test('removing every row leaves one blank data row', async () => {
  const made = create({
    totalsRow: true,
    rows: [
      ['a', 1],
      ['b', 2],
    ],
  });
  const loaded = await load(await made.book.xlsx.writeBuffer());
  loaded.table.removeRows(0, 2);
  loaded.table.commit();
  assert.deepEqual(values(loaded.sheet, 'B3', 'C3', 'B4', 'B5'), [null, null, 'Total', null]);
  const { xml } = await part(loaded.book);
  assert.match(xml, / ref="B2:C4" insertRow="1"/);
});

test('a value in the blank row is kept and is read as a data row', async () => {
  const made = create();
  made.sheet.getCell('B3').value = 'mine';
  made.table.showRowStripes = true;
  made.table.totalsRow = true;
  made.table.commit();
  assert.equal(made.sheet.getCell('B3').value, 'mine');
  made.table.totalsRow = false;
  made.table.commit();
  assert.equal(made.sheet.getCell('B3').value, 'mine');
  const { bytes, xml } = await part(made.book);
  assert.doesNotMatch(xml, /insertRow/);
  const loaded = await load(bytes);
  assert.deepEqual(loaded.table.rows, [['mine', null]]);
});

test('worksheet splices treat the blank row as a data row', async () => {
  const made = create({ totalsRow: true });
  assert.throws(() => made.sheet.spliceRows(3, 1), /every data row/);
  made.sheet.insertRow(3, [null, 'new', 5]);
  assert.deepEqual(made.table.rows, [
    ['new', 5],
    [null, null],
  ]);
  made.table.commit();
  assert.deepEqual(values(made.sheet, 'B3', 'C3', 'B4', 'B5'), ['new', 5, null, 'Total']);
  const above = create();
  above.sheet.spliceRows(1, 0, []);
  assert.deepEqual(above.table.rows, []);
  assert.match((await part(above.book)).xml, / ref="B3:C4" insertRow="1"/);
});

test('a streamed table knows the values of its blank row after they are released', async () => {
  for (const filled of [false, true]) {
    const output = new PassThrough();
    const received = buffer(output);
    const writer = new stream.xlsx.WorkbookWriter({ stream: output });
    const sheet = writer.addWorksheet('Data');
    sheet.addTable({ name: 'Stock', ref: 'A1', columns: [{ name: 'a' }, { name: 'b' }], rows: [] });
    // The value lands in the blank row of the table.
    if (filled) sheet.addRow([1, 2]).commit();
    else sheet.addRow([]).commit();
    sheet.addRow([3, 4]).commit();
    await writer.commit();
    const bytes = await received;
    const xml = strFromU8(unzipSync(bytes)['xl/tables/table1.xml']);
    assert.match(xml, / ref="A1:B2"/);
    assert.equal(xml.includes('insertRow'), !filled);
    const { table } = await load(bytes);
    assert.deepEqual(table.rows, filled ? [[1, 2]] : []);
  }
});
