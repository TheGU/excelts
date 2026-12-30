// Sheet copy code assigns one property after another, as ExcelJS allows.
import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';
import { strFromU8, unzipSync } from 'fflate';

const png =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

async function source() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.addTable({ name: 'T', ref: 'D1', columns: [{ name: 'x' }], rows: [[1]] });
  sheet.getCell('A2').dataValidation = { type: 'whole', operator: 'equal', formulae: [1] };
  sheet.getRow(1).addPageBreak();
  await sheet.protect('secret', { spinCount: 2, sort: true });
  book.addImage({ base64: png, extension: 'png' });
  return { book, sheet };
}

test('sheet properties of another workbook can be assigned one by one', async () => {
  const { book, sheet } = await source();
  const copy = new Workbook();
  const target = copy.addWorksheet('Data');
  target.getCell('D1').value = 'x';
  target.getCell('D2').value = 1;
  copy.media = book.media;
  for (const key of ['id', 'rowBreaks', 'dataValidations', 'sheetProtection', 'tables'])
    target[key] = sheet[key];
  assert.deepEqual(copy.media, book.media);
  const parts = async (input) => unzipSync(await input.xlsx.writeBuffer());
  const [a, b] = await Promise.all([parts(book), parts(copy)]);
  const tail = (files) =>
    strFromU8(files['xl/worksheets/sheet1.xml']).match(/<\/sheetData>.*<tableParts/s)[0];
  assert.equal(tail(b), tail(a));
  assert.equal(strFromU8(b['xl/tables/table1.xml']), strFromU8(a['xl/tables/table1.xml']));
  target.sheetProtection = null;
  assert.equal(target.sheetProtection, null);
  target.tables = {};
  assert.deepEqual(target.getTables(), []);
});

test('assigned sheet properties are checked like a model', async () => {
  const { book, sheet } = await source();
  const other = book.addWorksheet('Other');
  const protection = sheet.sheetProtection;
  assert.throws(() => (sheet.sheetProtection = { sheet: 'yes' }), TypeError);
  assert.equal(sheet.sheetProtection, protection);
  assert.throws(() => (sheet.rowBreaks = [{ id: 0 }]), RangeError);
  assert.equal(sheet.rowBreaks.length, 1);
  assert.throws(() => (sheet.dataValidations = { model: 1 }), TypeError);
  assert.throws(() => (sheet.tables = { U: { model: { name: 'U' } } }));
  assert.equal(sheet.getTable('T').name, 'T');
  // The failed assignment leaves the tables in place, in each way to read them.
  const table = sheet.getTable('T');
  assert.deepEqual(sheet.getTables(), [table]);
  sheet.tables = { T: table, again: table };
  assert.deepEqual(sheet.getTables(), [table]);
  sheet.removeTable('T');
  sheet.tables = { T: table };
  assert.deepEqual(
    sheet.getTables().map((restored) => [restored.name, restored === table]),
    [['T', false]],
  );
  assert.throws(() => (other.id = 1), RangeError);
  assert.throws(() => (other.id = 0), RangeError);
  assert.throws(
    () => (book.media = [{ type: 'image', extension: 'xml', base64: png }]),
    RangeError,
  );
  assert.throws(
    () => (book.media = [{ type: 'image', extension: 'png', filename: '/etc/hostname' }]),
    TypeError,
  );
  assert.equal(book.media.length, 1);
  other.id = 7;
  assert.equal(book.getWorksheet(7), other);
  assert.equal(book.getWorksheet(2), undefined);
  assert.equal(book.addWorksheet('Third').id, 2);
  // The copied table repeats a name of this workbook.
  other.tables = sheet.tables;
  await assert.rejects(book.xlsx.writeBuffer(), /Duplicate table name/);
  const writer = new stream.xlsx.WorkbookWriter({});
  assert.throws(() => (writer.addWorksheet('S').id = 2), TypeError);
});

test('assigned tables cannot overlap in any order', async () => {
  const { sheet } = await source();
  const book = new Workbook();
  const target = book.addWorksheet('Target');
  const own = target.addTable({
    name: 'Own',
    ref: 'C2',
    columns: [{ name: 'a' }, { name: 'b' }],
    rows: [[1, 2]],
  });
  const other = target.addTable({ name: 'Other', ref: 'H1', columns: [{ name: 'a' }], rows: [] });
  const before = target.model;
  for (const tables of [
    { ...sheet.tables, ...target.tables },
    { ...target.tables, ...sheet.tables },
    { Other: other, ...sheet.tables, Own: own },
  ]) {
    assert.throws(() => (target.tables = tables), /Overlapping tables/);
    assert.deepEqual(target.getTables(), [own, other]);
    assert.deepEqual(target.model, before);
    assert.equal(target.getTable('Own'), own);
  }
  own.addRow([3, 4]);
  own.commit();
  target.tables = { Other: other, Own: own };
  assert.deepEqual(target.getTables(), [other, own]);
  target.tables = { ...sheet.tables, Other: other };
  assert.deepEqual(
    target.getTables().map((table) => [table.name, table.range.range]),
    [
      ['T', 'D1:D2'],
      ['Other', 'H1:H2'],
    ],
  );
  assert.throws(() => own.commit(), /Detached table/);
});
