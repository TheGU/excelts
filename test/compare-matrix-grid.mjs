#!/usr/bin/env node
// Paired named matrix grid probe.
// Usage: node test/compare-matrix-grid.mjs /tmp/excelts-reference [--reference]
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
  sheetName: 'Area',
  row,
  col,
  address: `${String.fromCharCode(64 + col)}${row}`,
});
const addr = (value) =>
  value && { sheetName: value.sheetName, row: value.row, col: value.col, address: value.address };

async function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Area');
  const matrix = book.definedNames.getMatrix('Area');
  matrix.addCell('Area!B2');
  matrix.addCell('Area!F6');

  // Object point input and helper-created empty row remain sparse and enumerable.
  const grid = matrix.findSheet(point(2, 2), false);
  const emptyPoint = point(9, 3);
  const emptyRow = matrix.findSheetRow(grid, emptyPoint, true);
  const emptyAgain = matrix.findSheetRow(grid, emptyPoint, false);
  const sparse = {
    sheetKeys: Object.keys(grid),
    rowKeys: Object.keys(grid[2]),
    emptyRowKeys: Object.keys(emptyRow),
    sameEmptyRow: emptyAgain === emptyRow,
    rowCount: grid.length,
    sheetIsLazy: sheet.rowCount === 0,
  };

  // Remove a row, truncate the grid, then install a valid sparse whole row.
  const selection = book.definedNames.getMatrix('Selection');
  selection.addCell('Area!B3');
  selection.addCell('Area!D3');
  selection.addCell('Area!E5');
  selection.addCell('Area!C7');
  selection.addCell('Area!H10');
  const selectionGrid = selection.findSheet(point(3, 2), false);
  delete selectionGrid[5];
  const afterDelete = {
    keys: Object.keys(selectionGrid),
    removed: selection.findCell('Area!E5'),
  };
  const replacement = [];
  replacement[2] = {
    sheetName: 'Area',
    row: 7,
    col: 2,
    address: 'B7',
    $col$row: '$B$7',
  };
  replacement[6] = {
    sheetName: 'Area',
    row: 7,
    col: 6,
    address: 'F7',
    $col$row: '$F$7',
  };
  selectionGrid.length = 8;
  selectionGrid[7] = replacement;
  const afterReplace = {
    keys: Object.keys(selectionGrid),
    rowKeys: Object.keys(selectionGrid[7]),
    old: [
      addr(selection.findCell('Area!B3')),
      addr(selection.findCell('Area!D3')),
      addr(selection.findCell('Area!C7')),
      addr(selection.findCell('Area!H10')),
    ],
    replacement: [addr(selection.findCell('Area!B7')), addr(selection.findCell('Area!F7'))],
  };
  const bytes = await book.xlsx.writeBuffer();
  return { sparse, afterDelete, afterReplace, bytes };
}

async function exerciseSheetOnly(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Local');
  const sheetOnly = { sheetName: 'Data' };
  const rectangle = {
    sheetName: 'Data',
    top: 1,
    left: 1,
    bottom: 3,
    right: 3,
  };
  const pointInput = { sheetName: 'Data', row: '2', col: '1', address: 'A2', $col$row: '$A$2' };
  const misses = [sheetOnly, rectangle, pointInput].map((input) => matrix.findSheet(input, false));
  const created = matrix.findSheet(sheetOnly, true);
  const identities = [
    matrix.findSheet(sheetOnly, false) === created,
    matrix.findSheet(rectangle, false) === created,
    matrix.findSheet(pointInput, false) === created,
  ];
  const emptyKeys = Object.keys(created);
  const namesBeforeEdit = book.definedNames.model;
  assert.equal(created.length, 0);
  matrix.addCell('Data!A2');
  assert.equal(created[2][1].address, 'A2');
  matrix.removeCellEx(pointInput);
  assert.equal(created[2][1], undefined);
  matrix.addCell('Data!A2');
  const observed = {
    misses,
    empty: emptyKeys,
    identities,
    matrix: matrix.map((cell) => cell.address),
    namesBeforeEdit,
    definedNames: book.definedNames.model,
    rowCount: sheet.rowCount,
  };
  const bytes = await book.xlsx.writeBuffer();
  return { observed, bytes };
}

const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
let reference;
for (const Writer of libraries) {
  const result = await exercise(Writer);
  const { bytes, ...observed } = result;
  if (Writer === ExcelJS) reference = observed;
  else assert.deepEqual(observed, reference);
  assert.deepEqual(observed.sparse, {
    sheetKeys: ['2', '6', '9'],
    rowKeys: ['2'],
    emptyRowKeys: [],
    sameEmptyRow: true,
    rowCount: 10,
    sheetIsLazy: true,
  });
  assert.deepEqual(observed.afterDelete, { keys: ['3', '7', '10'], removed: undefined });
  assert.deepEqual(observed.afterReplace, {
    keys: ['3', '7'],
    rowKeys: ['2', '6'],
    old: [
      { sheetName: 'Area', row: 3, col: 2, address: 'B3' },
      { sheetName: 'Area', row: 3, col: 4, address: 'D3' },
      undefined,
      undefined,
    ],
    replacement: [
      { sheetName: 'Area', row: 7, col: 2, address: 'B7' },
      { sheetName: 'Area', row: 7, col: 6, address: 'F7' },
    ],
  });
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      copy.definedNames.getMatrix('Area').map((cell) => cell.address),
      ['B2', 'F6'],
    );
    assert.deepEqual(
      copy.definedNames.getMatrix('Selection').map((cell) => cell.address),
      ['B3', 'D3', 'B7', 'F7'],
    );
  }
}
let emptyReference;
for (const Writer of libraries) {
  const { observed, bytes } = await exerciseSheetOnly(Writer);
  if (Writer === ExcelJS) emptyReference = observed;
  else assert.deepEqual(observed, emptyReference);
  assert.deepEqual(observed, {
    misses: [undefined, undefined, undefined],
    empty: [],
    identities: [true, true, true],
    matrix: ['A2'],
    namesBeforeEdit: [],
    definedNames: [{ name: 'Local', ranges: ['Data!$A$2'] }],
    rowCount: 0,
  });
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet('Data').rowCount, 0);
    assert.deepEqual(copy.definedNames.model, [{ name: 'Local', ranges: ['Data!$A$2'] }]);
  }
}
console.log(`Verified sparse and empty matrix grids across ${2 * libraries.length ** 2} transfers`);
