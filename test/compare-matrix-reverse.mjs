#!/usr/bin/env node
// Paired live named matrix grid and row reverse probe.
// Usage: node test/compare-matrix-reverse.mjs /tmp/excelts-reference [--reference]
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

async function validCases(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('ReverseProbe');
  matrix.addCell('Data!C3');
  const grid = matrix.findSheet(point(3, 3), true);
  grid.length = 7;
  grid[1] = new Array(2);
  grid[4] = new Array(5);
  const row = matrix.findSheetRow(grid, point(3, 3), false);
  row.length = 7;
  assert.equal(grid.length, 7);
  assert.equal(Object.hasOwn(grid, 6), false);
  assert.equal(Object.hasOwn(row, 6), false);

  assert.equal(grid.reverse(), grid);
  assert.deepEqual(listed(matrix), ['Data!C3']);
  assert.equal(grid.length, 7);
  assert.equal(grid[3], row);
  assert.equal(grid[2].length, 5);
  assert.equal(grid[5].length, 2);
  assert.equal(Object.hasOwn(grid, 0), false);
  assert.equal(Object.hasOwn(grid, 6), false);
  assert.equal(row.reverse(), row);
  assert.deepEqual(listed(matrix), ['Data!C3']);
  assert.equal(row.length, 7);
  assert.equal(row[3]?.address, 'C3');

  // The custom method follows Array borrowing semantics for ordinary arrays.
  const borrowed = [1, , 3, 4];
  assert.equal(grid.reverse.call(borrowed), borrowed);
  assert.deepEqual(borrowed, [4, 3, , 1]);
  return book.xlsx.writeBuffer();
}

function invalidCase(Lib, kind) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix(`Invalid${kind}`);
  matrix.addCell('Data!A1');
  matrix.addCell(kind === 'Grid' ? 'Data!D4' : 'Data!D1');
  const grid = matrix.findSheet(point(1, 1), true);
  const view = kind === 'Grid' ? grid : matrix.findSheetRow(grid, point(1, 1), false);
  view.length = 7;
  if (Lib === ExcelJS) {
    view.reverse();
    assert.deepEqual(Object.keys(view), ['2', '5']);
    assert.deepEqual(listed(matrix), [kind === 'Grid' ? 'Data!D4' : 'Data!D1', 'Data!A1']);
  } else {
    const before = listed(matrix);
    assert.throws(() => view.reverse(), /Mismatched matrix address/);
    assert.deepEqual(listed(matrix), before);
  }
}

const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
let transfers = 0;
for (const Writer of libraries) {
  const bytes = await validCases(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(listed(copy.definedNames.getMatrix('ReverseProbe')), ['Data!C3']);
    transfers++;
  }
  invalidCase(Writer, 'Grid');
  invalidCase(Writer, 'Row');
}
console.log(`Verified matrix and row reverse across ${transfers} transfers`);
