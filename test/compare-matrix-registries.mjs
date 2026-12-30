#!/usr/bin/env node
// Compare live defined-name and matrix registries plus ordinary named-cell transfers.
// Usage: node test/compare-matrix-registries.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

async function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  book.addWorksheet('Empty');
  const names = book.definedNames;
  const registry = names.matrixMap;
  names.getRanges('Read');
  assert.deepEqual(Object.keys(registry), []);
  names.remove('Data!B1', 'Missing');
  assert.deepEqual(Object.keys(registry), ['Missing']);
  assert.deepEqual(Object.keys(registry.Missing.sheets), []);
  const matrix = names.getMatrix('Area');
  const sheets = matrix.sheets;
  assert.equal(registry.Area, matrix);
  assert.equal(names.getMatrix('Area'), matrix);

  names.add('Data!B2', 'Area');
  const firstGrid = sheets.Data;
  assert.ok(firstGrid);
  assert.equal(
    matrix.findSheet({ sheetName: 'Data', row: 2, col: 2, address: 'B2' }, false),
    firstGrid,
  );
  assert.equal(firstGrid[2][2].address, 'B2');

  names.add('Data!D4', 'Area');
  assert.equal(registry.Area, matrix);
  assert.equal(matrix.sheets, sheets);
  assert.equal(matrix.findCell('Data!D4').address, 'D4');
  matrix.removeCellEx({ sheetName: 'Data', row: 2, col: 2, address: 'B2' });
  assert.equal(matrix.findCell('Data!B2'), undefined);
  assert.equal(matrix.findCell('Data!D4').address, 'D4');

  const point = { sheetName: 'Empty', row: 3, col: 5, address: 'E3' };
  const emptyGrid = matrix.findSheet(point, true);
  assert.equal(sheets.Empty, emptyGrid);
  assert.equal(matrix.findSheet(point, false), emptyGrid);
  assert.equal(matrix.findCell('Data!D4').address, 'D4');
  assert.equal(sheet.rowCount, 0, 'registry operations do not allocate worksheet rows');

  names.add('Data!A1', 'Temporary');
  names.remove('Data!A1', 'Temporary');
  assert.deepEqual(Object.keys(registry.Temporary.sheets), ['Data']);
  assert.deepEqual(Object.keys(registry), ['Missing', 'Area', 'Temporary']);
  assert.deepEqual(Object.keys(sheets), ['Data', 'Empty']);
  const bytes = await book.xlsx.writeBuffer();
  return { bytes };
}

let expected;
for (const Writer of libraries) {
  const result = await exercise(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(result.bytes);
    const observed = {
      registryKeys: Object.keys(copy.definedNames.matrixMap),
      ranges: copy.definedNames.matrixMap.Area.map((cell) => cell.address),
      cell: copy.worksheets[0].getCell('D4').value,
      sheetKeys: Object.keys(copy.definedNames.matrixMap.Area.sheets),
      dataGrid: copy.definedNames.matrixMap.Area.sheets.Data !== undefined,
      lookedUpDataGrid:
        copy.definedNames
          .getMatrix('Area')
          .findSheet({ sheetName: 'Data', row: 4, col: 4, address: 'D4' }, false) !== undefined,
      emptyGrid:
        copy.definedNames
          .getMatrix('Area')
          .findSheet({ sheetName: 'Empty', row: 3, col: 5, address: 'E3' }, false) !== undefined,
    };
    assert.deepEqual(observed, {
      ranges: ['D4'],
      cell: null,
      registryKeys: ['Area'],
      sheetKeys: ['Data'],
      dataGrid: true,
      lookedUpDataGrid: true,
      emptyGrid: false,
    });
    if (expected) assert.deepEqual(observed, expected);
    expected = observed;
  }
}
console.log(
  `Verified live matrix registries and ordinary named-cell transfers (${libraries.length ** 2})`,
);
