#!/usr/bin/env node
// Paired named matrix grid row shift probe.
// Usage: node test/compare-matrix-shifts.mjs /tmp/excelts-reference [--reference]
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
  for (const grow of [false, true]) {
    const book = new Writer.Workbook();
    book.addWorksheet('Data');
    const m = book.definedNames.getMatrix('Coverage');
    for (const ref of ['B2', 'D4', 'F4', 'C6']) m.addCell('Data!' + ref);
    const grid = m.findSheet({ sheetName: 'Data', row: 2, col: 2 }, false);
    const inserted = [];
    inserted[1] = { sheetName: 'Data', row: 4, col: 1, address: 'A4', $col$row: '$A$4' };
    const removed = grow ? grid.splice(4, 0, inserted) : grid.splice(4, 1);
    assert.equal(grid.length, grow ? 8 : 6);
    assert.deepEqual(Object.keys(grid), grow ? ['2', '4', '5', '7'] : ['2', '5']);
    if (grow) {
      assert.deepEqual(removed, []);
      assert.equal(grid[4][1].address, 'A4');
    } else {
      assert.equal(removed.length, 1);
      assert.deepEqual(
        removed[0].filter(Boolean).map((c) => c.address),
        ['D4', 'F4'],
      );
    }
    // ExcelJS moves array slots but retains the original point coordinates, even in XLSX.
    const stale = Writer === ExcelJS;
    const index = grow ? 7 : 5;
    assert.equal(grid[index][3].row, stale ? 6 : index);
    const expected = grow
      ? stale
        ? ['B2', 'A4', 'D4', 'F4', 'C6']
        : ['B2', 'A4', 'D5', 'F5', 'C7']
      : ['B2', stale ? 'C6' : 'C5'];
    assert.deepEqual(
      m.map((c) => c.address),
      expected,
    );
    const bytes = await book.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(
        copy.definedNames.getMatrix('Coverage').map((c) => c.address),
        expected,
      );
    }
  }
}
console.log(
  referenceOnly
    ? 'Verified ExcelJS stale matrix coordinates'
    : 'Verified named grid growth and shrinkage across eight XLSX transfers',
);
