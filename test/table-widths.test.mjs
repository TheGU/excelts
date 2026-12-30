import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';

const options = (extra = {}) => ({
  name: 'Log',
  ref: 'B2',
  columns: [{ name: 'Date', width: 12 }, { name: 'Note' }],
  rows: [[1, 'a']],
  ...extra,
});
const widths = (sheet, ...numbers) => numbers.map((n) => sheet.getColumn(n).width);
const make = () => {
  const book = new Workbook();
  return { book, sheet: book.addWorksheet('Data') };
};

test('a table column width sets the worksheet column once', async () => {
  const { book, sheet } = make();
  const table = sheet.addTable(options());
  assert.deepEqual(widths(sheet, 2, 3), [12, undefined]);
  assert.equal(table.getColumn(0).width, undefined);
  assert.equal(table.model.columns[0].width, undefined);
  sheet.getColumn(2).width = 30;
  table.addRow([2, 'b']);
  table.commit();
  assert.equal(sheet.getColumn(2).width, 30);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('Data').getColumn(2).width, 30);
  const loaded = copy.getWorksheet('Data').getTable('Log');
  assert.equal(loaded.getColumn(0).width, undefined);
  copy.getWorksheet('Data').getColumn(2).width = 40;
  loaded.commit();
  assert.equal(copy.getWorksheet('Data').getColumn(2).width, 40);
});

test('a new or changed width is applied by the next commit only', () => {
  const { sheet } = make();
  const table = sheet.addTable(options());
  table.addColumn({ name: 'X', width: '40' }, ['v']);
  assert.equal(sheet.getColumn(4).width, undefined);
  assert.equal(table.getColumn(2).width, '40');
  table.commit();
  assert.equal(sheet.getColumn(4).width, 40);
  assert.equal(table.getColumn(2).width, undefined);
  // Only the width changes, so the grid is not rewritten.
  sheet.getCell('B3').value = 'edited';
  table.getColumn(0).width = 25;
  assert.equal(table.getColumn(0).width, 25);
  assert.equal(sheet.getColumn(2).width, 12);
  table.commit();
  assert.equal(sheet.getColumn(2).width, 25);
  assert.equal(sheet.getCell('B3').value, 'edited');
  sheet.getColumn(2).width = 30;
  table.commit();
  assert.equal(sheet.getColumn(2).width, 30);
});

test('invalid widths change nothing', () => {
  for (const width of [-1, 256, NaN, 'wide', {}]) {
    const { sheet } = make();
    assert.throws(
      () =>
        sheet.addTable(
          options({
            columns: [
              { name: 'A', width: 10 },
              { name: 'B', width },
            ],
          }),
        ),
      RangeError,
    );
    assert.equal(sheet.getTable('Log'), undefined);
    assert.equal(sheet.rowCount, 0);
    assert.equal(sheet.getColumn(2).width, undefined);
    const table = sheet.addTable(options());
    table.addColumn({ name: 'X', width }, ['v']);
    assert.throws(() => table.commit(), RangeError);
    assert.equal(sheet.getCell('D2').value, null);
    assert.equal(sheet.getColumn(4).width, undefined);
  }
  const { sheet } = make();
  sheet.addTable(options({ columns: [{ name: 'A', width: null }], rows: [] }));
  assert.equal(sheet.getColumn(2).width, undefined);
});

test('copies carry the worksheet widths, not a pending table width', () => {
  const { book, sheet } = make();
  const table = sheet.addTable(options());
  sheet.getColumn(2).width = 30;
  table.getColumn(0).width = 50;

  // A worksheet or workbook model holds the committed table.
  const copies = new Workbook();
  copies.model = book.model;
  const copy = copies.getWorksheet('Data');
  const other = make().sheet;
  other.model = { ...sheet.model, name: 'Data' };
  for (const target of [copy, other]) {
    assert.equal(target.getColumn(2).width, 30);
    target.getTable('Log').commit();
    assert.equal(target.getColumn(2).width, 30);
  }

  // The tables setter imports the draft of a foreign table.
  const foreign = make().sheet;
  foreign.tables = { Log: table };
  assert.equal(foreign.getColumn(2).width, undefined);
  foreign.getTable('Log').commit();
  assert.equal(foreign.getColumn(2).width, undefined);

  // A replaced draft applies its widths like an added column.
  table.model = options();
  assert.equal(sheet.getColumn(2).width, 30);
  table.commit();
  assert.equal(sheet.getColumn(2).width, 12);
});

test('table widths reach the file of the streaming writer', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Data');
  sheet.addTable(options());
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet('Data').getColumn(2).width, 12);
});
