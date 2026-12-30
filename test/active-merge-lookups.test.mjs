import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

test('find calls resolve active merge handles and leave misses outside the rectangle sparse', () => {
  for (const method of ['mergeCells', 'mergeCellsWithoutStyle']) {
    const sheet = new Workbook().addWorksheet();
    sheet.getCell('B2').value = 'title';
    sheet[method]('B2:D4');
    assert.equal(sheet.findCell('A3'), undefined);
    assert.equal(sheet.findCell('E3'), undefined);
    assert.equal(sheet.findRow(5), undefined);
    assert.equal(sheet.allocatedRows().length, 1);
    const cell = sheet.findCell('C3');
    assert.equal(cell.master.address, 'B2');
    assert.equal(sheet.allocatedRows().length, 2);
    const row = sheet.findRow(3);
    assert.equal(row.allocatedCells().length, 1);
    assert.equal(row.findCell(3), cell);
    assert.equal(row.findCell(1), undefined);
    assert.equal(sheet.getCell('C3'), cell);
    assert.equal(sheet.lastRow.number, 4);
    assert.equal(sheet.lastRow.allocatedCells().length, 0);
    assert.deepEqual(
      sheet.findRows(1, 5).map((r) => r.number),
      [, 2, 3, 4],
    );
    assert.equal(sheet.findRows(2, 3)[1], row);
    cell.value = 'edit';
    assert.equal(sheet.getCell('B2').value, 'edit');
    sheet.unMergeCells('D4');
    assert.equal(sheet.findCell('C3'), cell);
    assert.equal(cell.master, cell);
    assert.equal(cell.value, null);
  }
});

test('a lookup at XFD1048576 materializes one row and one follower even on a full-sheet merge', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('A1:XFD1048576');
  assert.equal(sheet.allocatedRows().length, 1);
  const last = sheet.findCell('XFD1048576');
  assert.equal(last.master.address, 'A1');
  assert.equal(last.value, null);
  assert.equal(sheet.lastRow.allocatedCells().length, 1);
  assert.equal(sheet.allocatedRows().length, 2);
  assert.equal(sheet.findRow(9).allocatedCells().length, 0);
  assert.deepEqual(
    sheet.findRows(500000, 2).map((r) => r.number),
    [500000, 500001],
  );
  assert.equal(sheet.allocatedRows().length, 5);
  assert.equal(sheet.columnCount, 16384);
  assert.equal(sheet.actualRowCount, 1048576);
  assert.throws(() => sheet.eachRow(() => assert.fail()), /merged cell limit/i);
  assert.equal(sheet.allocatedRows().length, 5);
});

test('lookups follow shifted rectangles and failed edits leave original handles intact', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('C2').value = 'label';
  sheet.mergeCells('C2:E4');
  const held = sheet.findCell('D4');
  assert.throws(() => sheet.spliceColumns(4, 1, [null, 'hidden']), /merged cells C2:E4/);
  assert.equal(sheet.findCell('D4'), held);
  sheet.spliceColumns(1, 1);
  assert.equal(sheet.findCell('C4').master.address, 'B2');
  assert.equal(sheet.findCell('D3').value, 'label');
  sheet.insertRow(1, ['before']);
  assert.equal(sheet.findCell('D5').master.address, 'B3');
  assert.equal(sheet.findCell('D2'), undefined);
  assert.equal(sheet.lastRow.number, 5);
});

test('a merged lookup cannot reopen a committed writer row', async () => {
  const book = new stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet('Merge');
  sheet.getCell('B2').value = 'committed';
  sheet.mergeCells('B2:D4');
  const third = sheet.findRow(3);
  assert.equal(third.findCell(3).master.address, 'B2');
  assert.equal(sheet.findCell('C3'), third.findCell(3));
  third.commit();
  assert.equal(sheet.findRow(3), undefined);
  assert.equal(sheet.findCell('C3'), undefined);
  assert.equal(sheet.findCell('C2'), undefined);
  assert.equal(sheet.lastRow.number, 4);
  assert.equal(sheet.findCell('D4').value, 'committed');
  await book.commit();
  assert.equal(sheet.findRow(4), undefined);
  assert.equal(sheet.findCell('D4'), undefined);
  const loaded = (await new Workbook().xlsx.load(book.stream.read())).getWorksheet();
  assert.equal(loaded.findCell('D4').master.address, 'B2');
});
