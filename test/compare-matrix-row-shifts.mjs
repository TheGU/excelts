#!/usr/bin/env node
// Paired named matrix row splice probe.
// Usage: node test/compare-matrix-row-shifts.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
for (const Writer of libraries) {
  for (const insert of [false, true]) {
    const book = new Writer.Workbook();
    book.addWorksheet('Data');
    const matrix = book.definedNames.getMatrix('Coverage');
    for (const ref of ['B2', 'D2', 'F2', 'B4']) matrix.addCell('Data!' + ref);
    const grid = matrix.findSheet({ sheetName: 'Data', row: 2, col: 2 }, false);
    const point = { sheetName: 'Data', col: 4, row: 2, address: 'D2', $col$row: '$D$2' };
    const removed = insert ? grid[2].splice(4, 0, point) : grid[2].splice(4, 1);
    assert.equal(grid[2].length, insert ? 8 : 6);
    assert.deepEqual(Object.keys(grid), ['2', '4']);
    assert.equal(grid[4][2].address, 'B4');
    assert.deepEqual(Object.keys(grid[2]), insert ? ['2', '4', '5', '7'] : ['2', '5']);
    assert.equal(grid[2][insert ? 7 : 5].address, Writer === ExcelJS ? 'F2' : insert ? 'G2' : 'E2');
    if (insert) {
      assert.deepEqual(removed, []);
    } else {
      assert.deepEqual(removed[0], point);
    }
    const stale = Writer === ExcelJS;
    const expected = insert
      ? stale
        ? ['B2', 'D2', 'D2', 'F2', 'B4']
        : ['B2', 'D2', 'E2', 'G2', 'B4']
      : stale
        ? ['B2', 'F2', 'B4']
        : ['B2', 'E2', 'B4'];
    assert.deepEqual(
      matrix.map((cell) => cell.address),
      expected,
    );
    const persisted = stale && insert ? ['B2', 'D2', 'E2', 'F2', 'B4'] : expected;
    const bytes = await book.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(
        copy.definedNames.getMatrix('Coverage').map((cell) => cell.address),
        persisted,
      );
    }
  }
}
console.log(
  referenceOnly
    ? 'Verified ExcelJS stale row-shift coordinates'
    : 'Verified named matrix row removal and insertion across eight XLSX transfers',
);
