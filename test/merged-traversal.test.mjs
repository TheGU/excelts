import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';

function mergedGrid() {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('B2:C4');
  sheet.mergeCells('F3:F6');
  sheet.getCell('A5').value = false;
  return sheet;
}

test('worksheet.eachRow visits blank merged extents in sparse row order once', () => {
  const sheet = mergedGrid();
  const seen = [];
  sheet.eachRow((row, number) => {
    const cells = [];
    row.eachCell((cell) => cells.push(cell.address));
    seen.push([number, row.number, cells]);
  });
  assert.deepEqual(seen, [
    [2, 2, ['C2']],
    [3, 3, ['B3', 'C3']],
    [4, 4, ['B4', 'C4', 'F4']],
    [5, 5, ['A5', 'F5']],
    [6, 6, ['F6']],
  ]);
});

test('row.eachCell visits blank merge followers in column order', () => {
  const sheet = mergedGrid();
  const seen = [];
  sheet.getRow(3).eachCell((cell, column) => seen.push([cell.address, column]));
  assert.deepEqual(seen, [
    ['B3', 2],
    ['C3', 3],
  ]);
});

test('merged projections keep live cell identity and writes through followers', () => {
  const sheet = mergedGrid();
  const accessed = sheet.getCell('C3');
  const seen = [];
  sheet.getRow(3).eachCell((cell) => seen.push(cell));
  assert.equal(seen[1], accessed);
  const follower = seen[0];
  assert.equal(follower.address, 'B3');
  follower.value = 'through';
  assert.equal(sheet.getCell('B2').value, 'through');
  assert.equal(sheet.getCell('B3'), follower);
});

test('column.eachCell includeEmpty spans merged rows and sparse gaps', () => {
  const sheet = mergedGrid();
  const merged = [];
  sheet.getColumn(6).eachCell((cell, row) => merged.push([cell.address, row]));
  assert.deepEqual(merged, [
    ['F2', 2],
    ['F3', 3],
    ['F4', 4],
    ['F5', 5],
    ['F6', 6],
  ]);
  const seen = [];
  sheet
    .getColumn(7)
    .eachCell({ includeEmpty: true }, (cell, row) => seen.push([cell.address, row]));
  assert.deepEqual(seen, [
    ['G1', 1],
    ['G2', 2],
    ['G3', 3],
    ['G4', 4],
    ['G5', 5],
    ['G6', 6],
  ]);
});
