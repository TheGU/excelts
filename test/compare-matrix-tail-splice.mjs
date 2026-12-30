#!/usr/bin/env node
// Paired named matrix grid tail splice probe.
// Usage: node test/compare-matrix-tail-splice.mjs /tmp/excelts-reference [--reference]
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
const arrayView = (value) => ({
  length: value.length,
  keys: Object.keys(value),
  values: [...value].map(addr),
});
const gridView = (value) => ({
  length: value.length,
  keys: Object.keys(value),
  rows: Object.fromEntries(Object.keys(value).map((key) => [key, arrayView(value[key])])),
});

async function exercise(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Coverage');
  for (const address of ['Data!B2', 'Data!D4', 'Data!F4', 'Data!C6']) matrix.addCell(address);
  const grid = matrix.findSheet(point(2, 2), false);
  const deleted = grid.splice(-3);
  const splice = {
    removed: gridView(deleted),
    grid: gridView(grid),
    survivors: matrix.map((cell) => cell.address),
  };
  assert.deepEqual(Object.keys(deleted), ['0', '2']);
  assert.equal(deleted[0].length, 7);
  assert.equal(deleted[2].length, 4);
  assert.deepEqual(
    deleted[0].filter(Boolean).map((c) => c.address),
    ['D4', 'F4'],
  );
  assert.equal(deleted[2][3].address, 'C6');
  assert.deepEqual(splice.survivors, ['B2']);
  matrix.addCell('Data!D4');
  splice.afterReinsert = { removed: gridView(deleted), found: addr(matrix.findCell('Data!D4')) };

  assert.deepEqual(splice.afterReinsert.removed, splice.removed);
  const cases = {};
  for (const [name, start, count] of [
    ['positive', 3, 3],
    ['negative', -2, 2],
    ['oversized', 2, 99],
    ['noop', 99, 2],
  ]) {
    const m = book.definedNames.getMatrix(name);
    for (const a of ['Data!A1', 'Data!C3', 'Data!E5']) m.addCell(a);
    const g = m.findSheet(point(1, 1), false);
    assert.equal(g.length, 6);
    const removed = g.splice(start, count);
    cases[name] = {
      removed: gridView(removed),
      grid: gridView(g),
      survivors: m.map((cell) => cell.address),
    };
  }
  // Row arrays accept individual points and retain holes through tail deletion.
  const rowMatrix = book.definedNames.getMatrix('RowCase');
  for (const address of ['Data!A2', 'Data!C2']) rowMatrix.addCell(address);
  const row = rowMatrix.findSheet(point(2, 1), false)[2];
  row[5] = point(2, 5);
  const rowRemoved = row.splice(-2);
  const rowCase = {
    removed: arrayView(rowRemoved),
    row: arrayView(row),
    survivors: rowMatrix.map((cell) => cell.address),
  };
  const bytes = await book.xlsx.writeBuffer();
  return { splice, cases, rowCase, bytes };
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
    const expected = {
      Coverage: ['B2', 'D4'],
      RowCase: ['A2', 'C2'],
      positive: ['A1'],
      negative: ['A1', 'C3'],
      oversized: ['A1'],
      noop: ['A1', 'C3', 'E5'],
    };
    for (const [name, addresses] of Object.entries(expected)) {
      assert.deepEqual(
        copy.definedNames.getMatrix(name).map((cell) => cell.address),
        addresses,
        name,
      );
    }
  }
}
console.log(
  referenceOnly
    ? 'Verified ExcelJS sparse tail splices'
    : 'Verified sparse grid and row tail splices across four transfers',
);
