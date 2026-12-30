#!/usr/bin/env node
// Paired named matrix grid pop probe.
// Usage: node test/compare-matrix-pop.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const addr = (value) =>
  value && { sheetName: value.sheetName, row: value.row, col: value.col, address: value.address };
const point = (row, col) => ({
  sheetName: 'Data',
  row,
  col,
  address: `${String.fromCharCode(64 + col)}${row}`,
});

async function exercise(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Test');
  matrix.addCell('Data!B2');
  const grid = matrix.findSheet(point(2, 2), false);
  const added = [];
  added[2] = point(3, 2);
  const pushed = grid.push(added);
  const removed = grid.pop();
  const returned = {
    length: removed?.length,
    keys: removed ? Object.keys(removed) : [],
    record: addr(removed?.[2]),
  };
  const afterPop = {
    gridLength: grid.length,
    gridKeys: Object.keys(grid),
    row2Keys: Object.keys(grid[2]),
    b2: addr(matrix.findCell('Data!B2')),
    b3: addr(matrix.findCell('Data!B3')),
  };
  // Reinsert the same coordinate: the prior pop result must remain independent.
  matrix.addCell('Data!B3');
  const afterReinsert = {
    returnedRecord: addr(removed?.[2]),
    returnedKeys: removed ? Object.keys(removed) : [],
    found: addr(matrix.findCell('Data!B3')),
  };

  // Rows take individual records. Push C2 and D2, then remove D2.
  const row = grid[2];
  const rowPush = row.push(point(2, 3), point(2, 4));
  const rowPop = {
    pushLength: rowPush,
    removedRecord: addr(row.pop()),
    rowLength: row.length,
    rowKeys: Object.keys(row),
    d2: addr(matrix.findCell('Data!D2')),
  };
  grid.length = 5;
  assert.equal(grid.pop(), undefined);
  grid.push([]);
  assert.deepEqual(grid.pop(), []);
  assert.equal(grid.length, 4);
  assert.equal(grid.pop()[2].address, 'B3');
  assert.equal(removed[2].address, 'B3');
  const bytes = await book.xlsx.writeBuffer();
  return { pushed, returned, afterPop, afterReinsert, rowPop, bytes };
}

const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
let reference;
for (const Writer of libraries) {
  const result = await exercise(Writer);
  const { bytes, ...observed } = result;
  if (Writer === ExcelJS) reference = observed;
  else assert.deepEqual(observed, reference);
  assert.deepEqual(observed, {
    pushed: 4,
    returned: {
      length: 3,
      keys: ['2'],
      record: { sheetName: 'Data', row: 3, col: 2, address: 'B3' },
    },
    afterPop: {
      gridLength: 3,
      gridKeys: ['2'],
      row2Keys: ['2'],
      b2: { sheetName: 'Data', row: 2, col: 2, address: 'B2' },
      b3: undefined,
    },
    afterReinsert: {
      returnedRecord: { sheetName: 'Data', row: 3, col: 2, address: 'B3' },
      returnedKeys: ['2'],
      found: { sheetName: 'Data', row: 3, col: 2, address: 'B3' },
    },
    rowPop: {
      pushLength: 5,
      removedRecord: point(2, 4),
      rowLength: 4,
      rowKeys: ['2', '3'],
      d2: undefined,
    },
  });
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      copy.definedNames.getMatrix('Test').map((cell) => cell.address),
      ['B2', 'C2'],
    );
  }
}
console.log(`Verified matrix and row pop across ${libraries.length ** 2} transfers`);
