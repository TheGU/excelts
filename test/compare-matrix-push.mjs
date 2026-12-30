#!/usr/bin/env node
// Paired live named matrix grid and row push probe.
// Usage: node test/compare-matrix-push.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const point = (row, col) => ({
  sheetName: 'Data',
  row,
  col,
  address: `${String.fromCharCode(64 + col)}${row}`,
});
const addr = (value) =>
  value && {
    sheetName: value.sheetName,
    row: value.row,
    col: value.col,
    address: value.address,
  };
const coordinates = (matrix) => matrix.map(addr);

async function exercise(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Test');
  const grid = matrix.findSheet(point(1, 2), true);
  const sparse = [];
  sparse[2] = point(1, 2);
  assert.equal(grid.push(undefined, sparse, []), 3);
  assert.equal(grid.length, 3);
  assert.equal(Object.hasOwn(grid, 0), Lib === ExcelJS);
  assert.deepEqual(Object.keys(grid[1]), ['2']);
  assert.deepEqual(addr(matrix.findCell('Data!B1')), point(1, 2));
  assert.deepEqual(coordinates(matrix), [point(1, 2)]);

  const row = grid[2];
  assert.equal(row.push(undefined, point(2, 1), undefined, point(2, 3)), 4);
  assert.equal(row.length, 4);
  for (const index of [0, 2]) {
    assert.equal(row[index], undefined);
    assert.equal(Object.hasOwn(row, index), Lib === ExcelJS);
  }
  assert.deepEqual(coordinates(matrix), [point(1, 2), point(2, 1), point(2, 3)]);

  const borrowed = [];
  assert.equal(grid.push.call(borrowed, 'x', 'y'), 2);
  assert.equal(row.push.call(borrowed, 'z'), 3);
  assert.deepEqual(borrowed, ['x', 'y', 'z']);

  const other = [];
  other[4] = point(3, 4);
  const last = [];
  last[6] = point(5, 6);
  assert.equal(grid.push(other, [], last), 6);
  assert.deepEqual(coordinates(matrix), [
    point(1, 2),
    point(2, 1),
    point(2, 3),
    point(3, 4),
    point(5, 6),
  ]);
  return book.xlsx.writeBuffer();
}

const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
let transfers = 0;
for (const Writer of libraries) {
  const bytes = await exercise(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      copy.definedNames.getMatrix('Test').map((cell) => cell.address),
      ['B1', 'A2', 'C2', 'D3', 'F5'],
    );
    transfers++;
  }
}
console.log(`Verified matrix and row push across ${transfers} transfers`);
