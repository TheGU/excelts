import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';

test('sparse grid queries distinguish occupied columns, last coordinate and absent entries', () => {
  const sheet = new Workbook().addWorksheet();
  assert.equal(sheet.lastColumn, undefined);
  assert.equal(sheet.lastRow, undefined);
  assert.equal(sheet.findCell('Z99'), undefined);
  assert.equal(sheet.rowCount, 0);
  sheet.getCell('C3').value = 5;
  sheet.getCell('C4').value = 7;
  sheet.getCell('A4').value = 'A';
  sheet.getRow(7);
  sheet.getColumn(6);
  assert.equal(sheet.columnCount, 3);
  assert.equal(sheet.actualColumnCount, 2);
  assert.equal(sheet.lastColumn.letter, 'C');
  assert.equal(sheet.lastRow.number, 7);
  assert.equal(sheet.findCell(3, 3), sheet.getCell('C3'));
  assert.equal(sheet.findCell('B4'), undefined);
  assert.deepEqual(
    sheet.findRows(1, 9).map((row) => row.number),
    [, , 3, 4, , , 7],
  );
  assert.deepEqual(sheet.getSheetValues(), [, , , [, , , 5], [, 'A', , 7], , , []]);
  assert.deepEqual(sheet.findRows(12, 2), []);
  assert.equal(sheet.findRow(2), undefined);
  assert.equal(sheet.hasMerges, false);
  sheet.mergeCells('A8:C9');
  assert.equal(sheet.hasMerges, true);
});

test('addRows validates an entire batch before attaching rows', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: 'name', header: 'Name' }];
  const rows = sheet.addRows([['one'], { name: 'two' }]);
  assert.equal(rows[1], sheet.lastRow);
  assert.deepEqual(sheet.getSheetValues(), [, [, 'Name'], [, 'one'], [, 'two']]);
  assert.throws(() => sheet.addRows([['new'], [Infinity]]));
  assert.equal(sheet.rowCount, 3);
  assert.equal(sheet.findRow(4), undefined);
});
