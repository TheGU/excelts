#!/usr/bin/env node
// Paired live named matrix grid and row copyWithin probe.
// Usage: node test/compare-matrix-copy.mjs /tmp/excelts-reference [--reference]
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
const survivors = ['Data!B1', 'Data!C1', 'Data!A2', 'Data!B2', 'Other!D1'];

function copyCases(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  book.addWorksheet('Other');
  const matrix = book.definedNames.getMatrix('CopyProbe');
  matrix.addCell('Data!A1:C2');
  matrix.addCell('Other!D1');
  matrix.addCell('Data!A4:B4'); // row 3 is a hole in the live grid
  const grid = matrix.findSheet(point('Data', 1, 1), true);
  const row1 = matrix.findSheetRow(grid, point('Data', 1, 1), false);
  const row2 = matrix.findSheetRow(grid, point('Data', 2, 1), false);
  assert.equal(grid.length, 5);

  // A self-copy is a no-op, including sparse row slots.
  const beforeSelf = listed(matrix);
  assert.equal(grid.copyWithin(0, 0), grid);
  assert.deepEqual(listed(matrix), beforeSelf);
  assert.equal(grid.length, 5);

  // The reserved first grid position is a hole and remains one after copying.
  assert.equal(grid.copyWithin(0, 0, 1), grid);
  assert.equal(Object.hasOwn(grid, 0), false);
  assert.deepEqual(listed(matrix), beforeSelf);

  // A negative destination clips the copy to a single hole at the end of the row.
  assert.equal(row1.copyWithin(1, 0, 1), row1);
  assert.equal(row1.length, 4);
  assert.deepEqual(listed(matrix), beforeSelf.slice(1));
  assert.equal(row2.copyWithin(-1, 0, -1), row2);
  assert.equal(row2.length, 4);
  assert.equal(grid.copyWithin(-1, 3, 4), grid);
  assert.deepEqual(Object.keys(grid), ['1', '2']);
  assert.deepEqual(listed(matrix), survivors);

  // The method remains borrowable on ordinary arrays.
  const borrowed = [[1], , [3], [4]];
  assert.equal(grid.copyWithin.call(borrowed, 1, 2, 4), borrowed);
  assert.deepEqual(borrowed, [[1], [3], [4], [4]]);

  // Mismatched live coordinates expose upstream's partial mutation/duplication
  // versus ExcelTS's atomic validation and throw.
  const invalid = new Lib.Workbook();
  invalid.addWorksheet('Data');
  const bad = invalid.definedNames.getMatrix('InvalidCopy');
  bad.addCell('Data!A1');
  bad.addCell('Data!D4');
  const badGrid = bad.findSheet(point('Data', 1, 1), true);
  if (Lib === ExcelJS) {
    assert.equal(badGrid.copyWithin(1, 3, 5), badGrid);
    assert.deepEqual(listed(bad), ['Data!D4', 'Data!D4']);
  } else {
    const before = listed(bad);
    assert.throws(() => badGrid.copyWithin(1, 3, 5), /Mismatched matrix address/);
    assert.deepEqual(listed(bad), before);
  }
  return book.xlsx.writeBuffer();
}

const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
let transfers = 0;
for (const Writer of libraries) {
  const bytes = await copyCases(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(listed(copy.definedNames.getMatrix('CopyProbe')), survivors);
    transfers++;
  }
}
console.log(`Verified matrix and row copyWithin across ${transfers} transfers`);
