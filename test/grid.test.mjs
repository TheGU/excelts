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

test('two-coordinate cell access normalizes decimal strings and shares keyed lookup', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Grid');
  assert.equal(sheet.findCell('2', '3'), undefined);
  assert.equal(sheet.rowCount, 0);
  const cell = sheet.getCell('2', '3');
  cell.value = 'stored';
  for (const pair of [
    [2, 3],
    ['2', 3],
    [2, '3'],
    [2, 'C'],
    ['2', 'c'],
  ]) {
    assert.equal(sheet.getCell(...pair), cell);
    assert.equal(sheet.findCell(...pair), cell);
  }
  assert.equal(sheet.getCell('$C$2'), cell);
  assert.equal(sheet.getCell('$C$2', undefined), cell);
  sheet.getColumn(1).key = 'C';
  sheet.getColumn(4).key = '3';
  for (const [key, address] of [
    ['C', 'A2'],
    ['3', 'D2'],
  ]) {
    const keyed = sheet.getCell('2', key);
    assert.equal(keyed, sheet.getCell(address));
    assert.equal(sheet.findCell(2, key), keyed);
  }
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().findCell('2', '3').value, 'stored');
});

test('invalid coordinate pairs never allocate sparse rows', () => {
  const sheet = new Workbook().addWorksheet();
  for (const pair of [[2], [2, undefined]]) {
    assert.throws(() => sheet.getCell(...pair), TypeError);
    assert.throws(() => sheet.findCell(...pair), TypeError);
  }
  for (const pair of [
    [true, 1],
    [1, ['2']],
    ['2.5', 3],
    ['-2', 1],
    [' 2', 1],
    ['1e2', 1],
    ['2', 0],
    ['0', 2],
    ['A1', 2],
    ['1048577', 1],
    [2, '0'],
    [2, '-2'],
    [2, 'XFE'],
    [2, '16385'],
    [2, '2.0'],
    [2, '1e2'],
    [2, ''],
  ]) {
    assert.throws(() => sheet.getCell(...pair), RangeError);
    assert.throws(() => sheet.findCell(...pair), RangeError);
  }
  assert.equal(sheet.rowCount, 0);
  assert.equal(sheet.columnCount, 0);
  assert.equal(sheet.getCell('1048576', '16384').address, 'XFD1048576');
});
