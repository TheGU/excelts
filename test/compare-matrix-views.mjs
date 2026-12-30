#!/usr/bin/env node
// Paired low-level CellMatrix view probe.
// Usage: node test/compare-matrix-views.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const point = { sheetName: 'Area', row: 4, col: 3, address: 'C4' };
const next = { ...point, col: 4, address: 'D4' };
const addr = (value) =>
  value && { sheetName: value.sheetName, row: value.row, col: value.col, address: value.address };

function lowLevel(matrix) {
  const missing = matrix.findSheet(point, false);
  const noParent = matrix.findSheetRow(undefined, point, false);
  const emptySheet = matrix.findSheet(point, true);
  const emptySheetAgain = matrix.findSheet(point, false);
  const emptySheetLength = emptySheet.length;
  const missingRow = matrix.findSheetRow(emptySheet, point, false);
  const emptyRow = matrix.findSheetRow(emptySheet, point, true);
  const emptyRowAgain = matrix.findSheetRow(emptySheet, point, false);
  const emptyRowLength = emptyRow.length;
  const absentCell = matrix.findRowCell(emptyRow, point, false);
  const madeCell = matrix.findRowCell(emptyRow, point, true);
  const retained = {
    indexedCell: addr(emptySheet[4][3]),
    sheetHasRow: 4 in emptySheet,
    rowHasCell: 3 in emptyRow,
    rowCell: addr(emptyRow[3]),
  };
  matrix.addCell('Area!D4');
  const added = addr(matrix.findRowCell(emptyRow, next, false));
  matrix.removeCellEx(next);
  const afterRemove = {
    retainedCell: addr(emptyRow[3]),
    removedCell: addr(matrix.findRowCell(emptyRow, next, false)),
    matrixRemoved: matrix.findCell('Area!D4'),
    rowHasCell: 4 in emptyRow,
    rowLength: emptyRow.length,
  };
  return {
    missing: missing === undefined,
    noParent: noParent === undefined,
    noRow: matrix.findRowCell(undefined, point, false) === undefined,
    emptySheetLength,
    sameEmptySheet: emptySheet === emptySheetAgain,
    missingRow: missingRow === undefined,
    emptyRowLength,
    sameEmptyRow: emptyRow === emptyRowAgain,
    absentCell: absentCell === undefined,
    madeCell: addr(madeCell),
    retained,
    added,
    afterRemove,
  };
}

async function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Area');
  const matrix = book.definedNames.getMatrix('Area');
  const low = lowLevel(matrix);
  // ExcelJS returns the supplied record verbatim, ExcelTS derives an address.
  const bare = { sheetName: 'Area', row: 3, col: 3 };
  const grid = matrix.findSheet(bare, false);
  const row = matrix.findSheetRow(grid, bare, true);
  const made = matrix.findRowCell(row, bare, true);
  assert.equal(made.address, Lib === ExcelJS ? undefined : 'C3');
  // Name cells, then check the view remains lazy and survives serialization.
  matrix.addCell('Area!B2');
  const beforeWrite = matrix.map((cell) => [cell.row, cell.col]);
  assert.equal(sheet.rowCount, 0);
  const selection = book.definedNames.getMatrix('Selection');
  selection.addCell('Area!C4');
  const selectionPoint = { sheetName: 'Area', row: 4, col: 3 };
  const selectionSheet = selection.findSheet(selectionPoint, false);
  const selectionRow = selection.findSheetRow(selectionSheet, selectionPoint, false);
  delete selectionRow[3];
  selectionRow[6] = {
    sheetName: 'Area',
    row: 4,
    col: 6,
    address: 'F4',
    $col$row: '$F$4',
  };
  selection.addCell('Area!H4');
  selectionRow.length = 7;
  const indexed = {
    keys: Object.keys(selectionRow),
    deleted: selection.findCell('Area!C4'),
    assigned: addr(selection.findRowCell(selectionRow, { ...selectionPoint, col: 6 }, false)),
  };
  const bytes = await book.xlsx.writeBuffer();
  return { low, beforeWrite, indexed, bytes };
}

const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const expected = ['B2', 'C3', 'C4'];
let referenceViews;
for (const Writer of libraries) {
  const { low, beforeWrite, indexed, bytes } = await exercise(Writer);
  if (Writer === ExcelJS) referenceViews = low;
  else assert.deepEqual(low, referenceViews);
  assert.deepEqual(beforeWrite, [
    [2, 2],
    [3, 3],
    [4, 3],
  ]);
  assert.deepEqual(indexed, {
    keys: ['6'],
    deleted: undefined,
    assigned: { sheetName: 'Area', row: 4, col: 6, address: 'F4' },
  });
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      copy.definedNames.getMatrix('Area').map((cell) => cell.address),
      expected,
    );
    assert.deepEqual(
      copy.definedNames.getMatrix('Selection').map((cell) => cell.address),
      ['F4'],
    );
  }
}
console.log(
  'Verified low-level matrix views and named address transfers (' + libraries.length ** 2 + ')',
);
