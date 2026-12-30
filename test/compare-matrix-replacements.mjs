#!/usr/bin/env node
// Paired named matrix grid replacement probe.
// Usage: node test/compare-matrix-replacements.mjs /tmp/excelts-reference [--reference]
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
  value && { sheetName: value.sheetName, row: value.row, col: value.col, address: value.address };
const rowView = (row) => ({
  length: row.length,
  keys: Object.keys(row),
  values: [...row].map(addr),
});
const gridView = (grid) => ({
  length: grid.length,
  keys: Object.keys(grid),
  rows: Object.fromEntries(Object.keys(grid).map((key) => [key, rowView(grid[key])])),
});

async function exercise(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Coverage');
  for (const address of ['Data!B2', 'Data!D4', 'Data!F4', 'Data!C6', 'Data!E7']) {
    matrix.addCell(address);
  }
  const grid = matrix.findSheet(point(2, 2), false);
  const single = Array(2);
  single[1] = point(4, 1); // A4
  const retainedSingle = grid.splice(4, 1, single);
  const singleResult = {
    removed: gridView(retainedSingle),
    grid: gridView(grid),
    names: matrix.map((cell) => cell.address),
  };
  assert.deepEqual(
    singleResult.removed.rows['0'].values.map((c) => c?.address),
    [undefined, undefined, undefined, undefined, 'D4', undefined, 'F4'],
  );
  assert.deepEqual(singleResult.names, ['B2', 'A4', 'C6', 'E7']);

  const two = Array(5);
  two[2] = point(5, 2); // B5
  two[4] = point(5, 4); // D5
  const last = Array(7);
  last[6] = point(6, 6); // F6
  const retainedTwo = grid.splice(5, 2, two, last);
  const twoResult = {
    removed: gridView(retainedTwo),
    grid: gridView(grid),
    names: matrix.map((cell) => cell.address),
  };
  assert.deepEqual(
    twoResult.removed.rows['1'].values.map((c) => c?.address),
    [undefined, undefined, undefined, 'C6'],
  );
  assert.deepEqual(twoResult.names, ['B2', 'A4', 'B5', 'D5', 'F6', 'E7']);
  assert.deepEqual(Object.keys(retainedTwo), ['1']);
  matrix.addCell('Data!G8');
  const bytes = await book.xlsx.writeBuffer();
  grid[4][3] = point(4, 3);
  grid[6][7] = point(6, 7);
  assert.deepEqual(gridView(retainedSingle), singleResult.removed);
  assert.deepEqual(gridView(retainedTwo), twoResult.removed);
  return { singleResult, twoResult, bytes };
}

const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
let reference;
for (const Writer of libraries) {
  const { bytes, ...observed } = await exercise(Writer);
  if (Writer === ExcelJS) reference = observed;
  else assert.deepEqual(observed, reference);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      copy.definedNames.getMatrix('Coverage').map((cell) => cell.address),
      ['B2', 'A4', 'B5', 'D5', 'F6', 'E7', 'G8'],
    );
  }
}
console.log(
  referenceOnly
    ? 'Verified ExcelJS equal-count matrix replacements'
    : 'Verified single and two-row replacements across four transfers',
);
