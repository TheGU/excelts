import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';

test('a successful row replacement detaches old cells, a failed one preserves them', () => {
  const row = new Workbook().addWorksheet().addRow([1, 2, 3]);
  const first = row.getCell(1);
  row.values = [undefined, 8];
  assert.equal(row.findCell(1), undefined);
  assert.notEqual(row.getCell(1), first);
  const second = row.getCell(2);
  assert.deepEqual(row.values, [, , 8]);
  assert.throws(() => {
    row.values = [4, NaN];
  }, TypeError);
  assert.equal(row.getCell(2), second);
  assert.deepEqual(row.values, [, , 8]);
  row.values = [];
  assert.deepEqual(row.values, []);
});

test('sparse and record rows distinguish allocated cells from populated ones', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: 'a' }, { key: 'b' }, { key: 'c' }];
  const row = sheet.addRow([]);
  row.values = { b: 'B', c: 'C' };
  assert.deepEqual(row.values, [, , 'B', 'C']);
  assert.equal(row.cellCount, 3);
  assert.equal(row.actualCellCount, 2);
  row.values = [, false, , 0, null];
  assert.equal(row.cellCount, 4);
  assert.equal(row.actualCellCount, 2);
  assert.equal(row.findCell(2), undefined);
  const visited = [];
  row.eachCell({ includeEmpty: true }, (cell, col) => {
    visited.push([col, cell.value]);
    if (col === 1) row.getCell(5).value = 'later';
  });
  assert.deepEqual(visited, [
    [1, false],
    [2, null],
    [3, 0],
    [4, null],
  ]);
  assert.equal(row.findCell(2), row.getCell(2));
  for (const n of [0, 1.5, 16385, NaN]) assert.throws(() => row.findCell(n));
});

test('getRows validates the whole range, returns existing rows and fills gaps', () => {
  const sheet = new Workbook().addWorksheet();
  const third = sheet.getRow(3);
  third.values = [1];
  assert.deepEqual(sheet.getRows(2, 2), [sheet.getRow(2), third]);
  assert.equal(sheet.getRows(1, 0), undefined);
  assert.equal(sheet.getRows(1, -1), undefined);
  for (const [start, length] of [
    [0, 1],
    [2, 1.1],
    [1, NaN],
    [1048576, 2],
  ]) {
    assert.throws(() => sheet.getRows(start, length), RangeError);
  }
  assert.equal(sheet.rowCount, 3);
  assert.equal(sheet.actualRowCount, 1);
  assert.equal(sheet.findRow(1), undefined);
  const visits = [];
  sheet.eachRow({ includeEmpty: true }, (row, n) => {
    visits.push([n, row.hasValues]);
    if (n === 1) sheet.getRow(4);
  });
  assert.deepEqual(visits, [
    [1, false],
    [2, false],
    [3, true],
  ]);
  assert.equal(sheet.rowCount, 4);
});
