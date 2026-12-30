import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';

function sales(sheet, name = 'Sales', ref = 'C3') {
  return sheet.addTable({
    name,
    ref,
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
}

for (const axis of ['Rows', 'Columns']) {
  const count = axis === 'Rows' ? 4 : 2;
  test(
    'splice' + axis + ' removes the table and moves its neighbor into the same cells',
    async () => {
      const book = new Workbook(),
        sheet = book.addWorksheet('Report');
      const registry = sheet.tables;
      const old = sales(sheet);
      sheet.getCell('D4').name = 'Discarded';
      const next = sales(sheet, 'Next', axis === 'Rows' ? 'C7' : 'E3');
      sheet.getCell(axis === 'Rows' ? 'D8' : 'F4').value = 88;
      sheet['splice' + axis](3, count);
      assert.equal(registry.Sales, undefined);
      assert.equal(registry.Next, next);
      assert.equal(next.ref, 'C3');
      assert.equal(next.model.autoFilterRef, 'C3:D5');
      assert.throws(() => old.commit(), /Detached/);
      const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
      for (const current of [sheet, copy.getWorksheet()]) {
        assert.deepEqual(Object.keys(current.tables), ['Next']);
        assert.equal(current.getTable('Next').model.tableRef, 'C3:D6');
        assert.equal(current.getCell('D4').value, 88);
        assert.equal(current.getCell('D6').formula, 'SUBTOTAL(109,Next[Amount])');
        assert.deepEqual(current.workbook.definedNames.getRanges('Discarded').ranges, []);
      }
    },
  );

  test('splice' + axis + ' replaces an imported table and releases its name', async () => {
    const book = new Workbook();
    sales(book.addWorksheet('Report'));
    const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    const sheet = copy.getWorksheet();
    const table = sheet.getTable('Sales');
    const rows = Array.from({ length: count }, () => []);
    rows[0] = [null, null, 'replacement'];
    sheet['splice' + axis](3, count, ...rows);
    assert.equal(sheet.getCell('C3').value, 'replacement');
    assert.equal(sheet.getCell('D6').value, null);
    assert.equal(sheet.getTables().length, 0);
    assert.throws(() => table.store(), /Detached/);
    const reused = sales(sheet);
    assert.equal(sheet.getTable('Sales'), reused);
    assert.throws(() => table.commit(), /Detached/);
  });
}

test('removal uses the registration key after a committed rename', () => {
  const sheet = new Workbook().addWorksheet();
  const table = sales(sheet);
  table.name = 'Renamed';
  table.commit();
  assert.equal(sheet.getTable('Sales'), table);
  sheet.spliceRows(3, 4);
  assert.deepEqual(Object.keys(sheet.tables), []);
  assert.throws(() => table.commit(), /Detached/);
  sales(sheet, 'Renamed');
});

test('pending changes to table data, names or coordinates block implicit removal', () => {
  for (const edit of [
    (t) => {
      t.ref = 'G8';
    },
    (t) => {
      t.name = 'Draft';
    },
    (t) => {
      t.getColumn(1).name = 'Draft';
    },
    (t) => {
      t.model.rows[0][1] = 42;
    },
    (t) => t.addRow(['C', 8]),
    (t) => t.cacheState(),
  ]) {
    const sheet = new Workbook().addWorksheet();
    const table = sales(sheet);
    edit(table);
    assert.throws(() => sheet.spliceRows(3, 4), /commit/i);
    assert.equal(sheet.getTable('Sales'), table);
    assert.equal(sheet.getCell('D4').value, 2);
    table.commit();
  }
});

test('a later failure leaves all covered tables attached', () => {
  for (const fail of [
    (s) => s.spliceRows(3, 5),
    (s) => s.spliceRows(3, 4, [NaN]),
    (s) => s.spliceColumns(3, 2, [], [NaN]),
    (s) => s.getRow(4).splice(3, 2),
    (s) => s.spliceColumns(3, 1),
    (s) => {
      s.getCell('D8').value = { formula: 'A1', ref: 'D8:E8', shareType: 'array' };
      s.spliceColumns(3, 2);
    },
  ]) {
    const sheet = new Workbook().addWorksheet();
    const first = sales(sheet),
      other = sales(sheet, 'Next', 'G7');
    assert.throws(() => fail(sheet));
    assert.equal(sheet.getTable('Sales'), first);
    assert.equal(sheet.getTable('Next'), other);
    assert.equal(sheet.getCell('D4').value, 2);
    assert.equal(other.ref, 'G7');
    first.commit();
    other.commit();
  }
});

test('one-row tables still require a worksheet splice', () => {
  const sheet = new Workbook().addWorksheet();
  const table = sheet.addTable({
    name: 'Single',
    ref: 'C3',
    headerRow: false,
    columns: [{ name: 'Item' }],
    rows: [['Tea']],
  });
  assert.throws(() => sheet.getRow(3).splice(3, 1), /table/i);
  assert.equal(sheet.getTable('Single'), table);
  sheet.spliceRows(3, 1);
  assert.equal(sheet.getTable('Single'), undefined);
});

test('streaming sheets can remove a table before the first row commit', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Report');
  sales(sheet);
  sheet.getCell('E7').value = 55;
  sheet.spliceColumns(3, 2);
  sheet.getRow(7).commit();
  assert.throws(() => sheet.spliceColumns(3, 1), /commit/i);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.deepEqual(copy.getWorksheet().getTables(), []);
  assert.equal(copy.getWorksheet().getCell('C7').value, 55);
});

test('deleting several tables releases their names but leaves literal formulas alone', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Report');
  const first = sales(sheet),
    second = sales(sheet, 'Other', 'G3');
  const third = sales(sheet, 'After', 'C7');
  sheet.getCell('A1').value = { formula: 'SUM(Sales[Amount])', result: 6 };
  sheet.spliceRows(3, 4);
  assert.deepEqual(Object.keys(sheet.tables), ['After']);
  assert.equal(third.ref, 'C3');
  for (const table of [first, second]) assert.throws(() => table.commit(), /Detached/);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('A1').formula, 'SUM(Sales[Amount])');
  assert.equal(copy.getWorksheet().getTable('After').ref, 'C3');
  const other = book.addWorksheet('Reuse');
  sales(other);
  sales(other, 'Other', 'G3');
});

test('a later pending table change rolls back an earlier scheduled removal', () => {
  const sheet = new Workbook().addWorksheet();
  const first = sales(sheet),
    second = sales(sheet, 'Later', 'G3');
  second.ref = 'H10';
  assert.throws(() => sheet.spliceRows(3, 4), /commit/i);
  assert.equal(sheet.getTable('Sales'), first);
  assert.equal(sheet.getTable('Later'), second);
  assert.equal(sheet.getCell('C3').value, 'Team');
  assert.equal(second.ref, 'H10');
  first.commit();
});
