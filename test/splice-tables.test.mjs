import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, ModelContainer, stream } from '@thegu/excelts';

function fixture() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'C3',
    totalsRow: true,
    columns: [
      { name: 'Team' },
      { name: 'Amount', totalsRowFunction: 'sum', totalsRowResult: 6, filterButton: true },
    ],
    rows: [
      ['A', 2],
      ['B', 4],
    ],
  });
  sheet.getCell('D4').name = 'FirstAmount';
  sheet.getCell('D4').note = 'Edited';
  sheet.getCell('D4').numFmt = '0.00';
  sheet.getCell('D4').value = 7;
  return { book, sheet, table };
}
function check(sheet) {
  const table = sheet.getTable('Sales');
  assert.equal(table.ref, 'E4');
  assert.deepEqual(table.model.tl, { address: 'E4', row: 4, col: 5, $col$row: '$E$4' });
  assert.equal(table.model.tableRef, 'E4:F7');
  assert.equal(table.model.autoFilterRef, 'E4:F6');
  assert.equal(table.getColumn(1).filterButton, true);
  assert.equal(sheet.getCell('F5').value, 7);
  assert.equal(sheet.getCell('F5').name, 'FirstAmount');
  assert.equal(sheet.getCell('F5').note, 'Edited');
  assert.equal(sheet.getCell('F5').numFmt, '0.00');
  assert.equal(sheet.getCell('F7').formula, 'SUBTOTAL(109,Sales[Amount])');
  assert.equal(sheet.getCell('F7').result, 6);
}

test('whole table shifts keep live drafts, cell edits, labels, filters and cached totals', async () => {
  const { book, sheet, table } = fixture();
  const model = table.model;
  const amount = table.getColumn(1);
  sheet.insertRow(3, ['Title']);
  sheet.spliceColumns(3, 0, ['left'], ['right']);
  assert.equal(table.model, model);
  assert.equal(amount.name, 'Amount');
  assert.equal(table, sheet.getTable('Sales'));
  table.commit();
  check(sheet);
  const container = await new ModelContainer().xlsx.load(await book.xlsx.writeBuffer());
  const copy = await new Workbook().xlsx.load(await container.xlsx.writeBuffer());
  check(copy.getWorksheet());
  const clone = new Workbook();
  clone.model = book.model;
  check(clone.getWorksheet());
  sheet.spliceRows(2, 1);
  sheet.spliceColumns(3, 2);
  assert.equal(table.ref, 'C3');
  assert.equal(table.model.tableRef, 'C3:D6');
  assert.equal(sheet.getCell('D4').value, 7);
  assert.equal(sheet.getCell('D4').name, 'FirstAmount');
  amount.name = 'Net';
  table.commit();
  assert.equal(sheet.getCell('D6').formula, 'SUBTOTAL(109,Sales[Net])');
});

test('pending row edits and cacheState travel with the table until commit', async () => {
  const { book, sheet, table } = fixture();
  table.cacheState();
  table.addRow(['C', 9]);
  sheet.spliceRows(1, 1, [], [], []);
  assert.equal(table.ref, 'C5');
  assert.equal(table.model.tableRef, 'C5:D8');
  assert.equal(table.rows.length, 3);
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(saved.getWorksheet().getTable('Sales').model.tableRef, 'C5:D8');
  assert.equal(saved.getWorksheet().getCell('D6').value, 7);
  sheet.getCell('C3').value = 'safe';
  table.commit();
  assert.equal(sheet.getCell('C3').value, 'safe');
  assert.equal(sheet.getCell('C8').value, 'C');
  assert.equal(table.model.tableRef, 'C5:D9');
  assert.equal(table.model.autoFilterRef, 'C5:D8');
});

test('shifts affect only later tables and move merges in the same edit', () => {
  const { sheet, table } = fixture();
  const first = sheet.addTable({
    name: 'First',
    ref: 'A1',
    columns: [{ name: 'Label' }],
    rows: [['before']],
  });
  const last = sheet.addTable({
    name: 'Last',
    ref: 'F10',
    headerRow: false,
    columns: [{ name: 'End' }],
    rows: [['after']],
  });
  sheet.mergeCells('H9:I10');
  sheet.getCell('H9').value = 'merged';
  sheet.insertRows(3, [[], []]);
  sheet.spliceColumns(2, 0, []);
  assert.deepEqual([first.ref, table.ref, last.ref], ['A1', 'D5', 'G12']);
  assert.equal(sheet.getCell('G12').value, 'after');
  assert.equal(sheet.getCell('J12').master.address, 'I11');
  sheet.duplicateRow(2, 1, true);
  assert.equal(last.ref, 'G13');
  assert.equal(table.ref, 'D6');
});

test('cuts, detached geometry, invalid input and overflow leave earlier tables unchanged', () => {
  for (const fail of [
    (s) => s.spliceRows(3, 1),
    (s) => s.spliceRows(3, 1, ['', '', 'Team', 'Amount']),
    (s) => s.spliceRows(6, 1),
    (s) => s.spliceRows(4, 2),
    (s) => s.spliceRows(5, 3),
    (s) => s.insertRow(6, [NaN]),
    (s) => s.spliceColumns(2, 2),
    (s) => s.spliceColumns(4, 0, []),
    (s) => s.getRow(4).splice(1, 0, 2),
    (s) => s.insertRow(1, [NaN]),
    (s) => s.spliceColumns(1, 0, [NaN]),
    (s) => {
      s.getCell('Z1048576').name = 'Edge';
      s.insertRow(1, []);
    },
    (s) => {
      s.getCell('XFD8').name = 'Edge';
      s.spliceColumns(1, 0, []);
    },
    (s) => {
      s.getTable('Other').ref = 'J3';
      s.insertRow(1, []);
    },
    (s) => {
      Object.freeze(s.getTable('Other').model);
      s.spliceColumns(1, 0, []);
    },
  ]) {
    const { sheet, table } = fixture();
    const other = sheet.addTable({
      name: 'Other',
      ref: 'G3',
      columns: [{ name: 'Code' }],
      rows: [[1]],
    });
    assert.throws(() => fail(sheet));
    assert.equal(table.ref, 'C3');
    assert.equal(table.model.tableRef, 'C3:D6');
    assert.equal(other.model.tableRef, 'G3:G4');
    assert.equal(sheet.getCell('G4').value, 1);
    assert.equal(sheet.getCell('D4').name, 'FirstAmount');
    assert.equal(sheet.getCell('D4').value, 7);
  }
});

test('a streaming sheet moves tables before its first committed row', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Report');
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'A1',
    columns: [{ name: 'Team' }],
    rows: [['A']],
  });
  sheet.insertRow(1, ['Title']);
  sheet.spliceColumns(1, 0, []);
  sheet.getRow(1).commit();
  assert.throws(() => sheet.insertRow(1, []), /commit/);
  assert.equal(table.ref, 'B2');
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  const moved = copy.getWorksheet('Report');
  assert.equal(moved.getTable('Sales').ref, 'B2');
  assert.equal(moved.getCell('B1').value, 'Title');
  assert.equal(moved.getCell('B2').value, 'Team');
  assert.equal(moved.getCell('B3').value, 'A');
});

test('table geometry at the worksheet boundary rejects overflow before any movement', () => {
  const { sheet, table } = fixture();
  const final = sheet.addTable({
    name: 'Last',
    ref: 'XFD1048576',
    headerRow: false,
    columns: [{ name: 'End' }],
    rows: [[1]],
  });
  assert.throws(() => sheet.insertRow(1, []), RangeError);
  assert.throws(() => sheet.spliceColumns(1, 0, []), RangeError);
  assert.equal(table.ref, 'C3');
  assert.equal(final.ref, 'XFD1048576');
  assert.equal(sheet.getCell('XFD1048576').value, 1);
});
