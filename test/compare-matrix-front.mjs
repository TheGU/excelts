#!/usr/bin/env node
// Paired live named matrix grid and row shift/unshift probe.
// Usage: node test/compare-matrix-front.mjs /tmp/excelts-reference [--reference]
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
const addr = (value) => value && `${value.sheetName}!${value.address}`;
const listed = (matrix) => matrix.map(addr);

async function roundTripCase(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('FrontProbe');
  matrix.addCell('Data!C3');
  const grid = matrix.findSheet(point(3, 3), true);
  grid.length = 6;
  grid[2] = new Array(3);
  grid[4] = new Array(5);
  const row = matrix.findSheetRow(grid, point(3, 3), false);
  row.length = 6;
  assert.equal(grid.length, 6);
  assert.equal(row.length, 6);
  assert.equal(Object.hasOwn(grid, 1), false);
  assert.equal(Object.hasOwn(grid, 5), false);

  // ExcelJS stores an explicit undefined at zero; ExcelTS normalizes it to a hole.
  assert.equal(grid.unshift(undefined), 7);
  assert.equal(grid.length, 7);
  assert.equal(grid[3].length, 3);
  assert.equal(grid[5].length, 5);
  assert.equal(grid[0], undefined);
  assert.equal(Object.hasOwn(grid, 0), Lib === ExcelJS);
  assert.equal(grid[4][3].address, Lib === ExcelJS ? 'C3' : 'C4');
  assert.equal(grid.shift(), undefined);
  assert.equal(grid.length, 6);
  assert.equal(grid[2].length, 3);
  assert.equal(grid[4].length, 5);
  assert.deepEqual(listed(matrix), ['Data!C3']);

  assert.equal(row.unshift(undefined), 7);
  assert.equal(row[4].address, Lib === ExcelJS ? 'C3' : 'D3');
  assert.equal(row.shift(), undefined);
  assert.equal(row.length, 6);
  assert.deepEqual(listed(matrix), ['Data!C3']);

  // Empty views retain their ordinary array return values and lengths.
  const emptyGrid = book.definedNames.getMatrix('Empty').findSheet(point(1, 1), true);
  assert.equal(emptyGrid.shift(), undefined);
  assert.equal(emptyGrid.unshift(), 0);
  assert.equal(emptyGrid.length, 0);
  emptyGrid.length = 6;
  emptyGrid[2] = new Array(3);
  emptyGrid[4] = new Array(5);
  assert.equal(emptyGrid.shift(), undefined);
  assert.deepEqual(
    emptyGrid.map((r) => r.length),
    [, 3, , 5, ,],
  );
  const emptyRow = [];
  assert.equal(row.shift.call(emptyRow), undefined);
  assert.equal(row.unshift.call(emptyRow), 0);

  // Borrowed methods keep Array semantics on plain arrays.
  const borrowed = [1, , 3];
  assert.equal(grid.unshift.call(borrowed, 0), 4);
  assert.deepEqual(borrowed, [0, 1, , 3]);
  assert.equal(row.shift.call(borrowed), 0);
  assert.deepEqual(borrowed, [1, , 3]);
  return book.xlsx.writeBuffer();
}

function occupiedZeroCase(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('OccupiedZero');
  matrix.addCell('Data!A1');
  const grid = matrix.findSheet(point(1, 1), true);
  grid.length = 3;
  if (Lib === ExcelJS) {
    // ExcelJS moves the point to the reserved slot, leaving its coordinates stale.
    assert.equal(grid.shift(), undefined);
    assert.deepEqual(listed(matrix), ['Data!A1']);
  } else {
    const before = listed(matrix);
    assert.throws(() => grid.shift(), RangeError);
    assert.deepEqual(listed(matrix), before);
  }
}

const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
let transfers = 0;
for (const Writer of libraries) {
  const bytes = await roundTripCase(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(listed(copy.definedNames.getMatrix('FrontProbe')), ['Data!C3']);
    transfers++;
  }
  occupiedZeroCase(Writer);
}
console.log(`Verified matrix and row shift/unshift across ${transfers} transfers`);
