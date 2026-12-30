#!/usr/bin/env node
// Paired live named matrix grid and row fill(undefined) probe.
// Usage: node test/compare-matrix-fill.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const point = (sheetName, row, col) => ({
  sheetName,
  row,
  col,
  address: `${String.fromCharCode(64 + col)}${row}`,
});
const addr = (value) => value && `${value.sheetName}!${value.address}`;
const listed = (matrix) => matrix.map(addr);

function fillCases(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  book.addWorksheet('Other');
  const matrix = book.definedNames.getMatrix('FillProbe');
  matrix.addCell('Data!A1:C2');
  matrix.addCell('Data!A3:B3');
  const grid = matrix.findSheet(point('Data', 1, 1), true);
  const heldRow = matrix.findSheetRow(grid, point('Data', 2, 1), false);
  const full = matrix.findSheetRow(grid, point('Data', 1, 1), false);
  assert.equal(full.fill(undefined), full);
  assert.equal(full.length, 4);
  assert.equal(Object.hasOwn(full, 1), Lib === ExcelJS);
  assert.deepEqual(listed(matrix), ['Data!A2', 'Data!B2', 'Data!C2', 'Data!A3', 'Data!B3']);

  assert.equal(heldRow.fill(undefined, -3, -1), heldRow);
  assert.equal(heldRow.length, 4);
  assert.equal(Object.hasOwn(heldRow, 2), Lib === ExcelJS);
  assert.deepEqual(listed(matrix), ['Data!C2', 'Data!A3', 'Data!B3']);
  // Held rows remain the live row view after partial clear.
  assert.equal(heldRow, matrix.findSheetRow(grid, point('Data', 2, 1), false));

  // Grid fill uses row bounds, including negative bounds, on the live grid.
  const beforeNegative = grid.length;
  assert.equal(grid.fill(undefined, -1), grid);
  assert.equal(grid.length, beforeNegative);
  assert.equal(Object.hasOwn(grid, beforeNegative - 1), Lib === ExcelJS);
  const borrowedGrid = [[1], [2], [3]];
  assert.equal(grid.fill.call(borrowedGrid, undefined, -2, -1), borrowedGrid);
  assert.deepEqual(borrowedGrid, [[1], undefined, [3]]);

  matrix.addCell('Other!A1:B2');
  const otherGrid = matrix.sheets.Other;
  const previous = otherGrid[1];
  assert.equal(grid.fill.call(otherGrid, undefined), otherGrid);
  assert.equal(otherGrid.length, 3);
  assert.equal(otherGrid[1], undefined);
  assert.equal(Object.hasOwn(otherGrid, 0), Lib === ExcelJS);
  // ExcelJS retains an ordinary detached row. ExcelTS follows the coordinate.
  assert.equal(previous.length, Lib === ExcelJS ? 3 : 0);
  assert.equal(previous[1]?.address, Lib === ExcelJS ? 'A1' : undefined);
  assert.deepEqual(listed(matrix), ['Data!C2']);
  matrix.addCell('Other!D1');
  assert.equal(previous[4]?.address, Lib === ExcelJS ? undefined : 'D1');
  assert.deepEqual(listed(matrix), ['Data!C2', 'Other!D1']);
  return book.xlsx.writeBuffer();
}

const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
let transfers = 0;
for (const Writer of libraries) {
  const bytes = await fillCases(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(listed(copy.definedNames.getMatrix('FillProbe')), ['Data!C2', 'Other!D1']);
    transfers++;
  }
}
console.log(`Verified matrix and row fill across ${transfers} transfers`);
