#!/usr/bin/env node
// Compare qualified decimal-string points across matrix and name methods.
// Usage: node test/compare-matrix-points.mjs /tmp/excelts-reference [--reference]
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

const point = {
  sheetName: 'Data',
  row: '2',
  col: '1',
  address: 'A2',
  $col$row: '$A$2',
};
const coordinates = (value) =>
  value && {
    sheetName: value.sheetName,
    row: Number(value.row),
    col: Number(value.col),
    address: value.address,
  };
const expectedPoint = { sheetName: 'Data', row: 2, col: 1, address: 'A2' };

async function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Point');
  const empty = names.getMatrix('EmptyControl');
  assert.equal(empty.findCellEx(point, false), undefined);
  assert.deepEqual(names.getNamesEx(point), []);
  assert.deepEqual(names.model, [], 'empty controls do not register names');

  matrix.addCellEx(point);
  assert.deepEqual(coordinates(matrix.findCellEx(point)), expectedPoint);
  assert.deepEqual(coordinates(matrix.getCellEx(point)), expectedPoint);
  matrix.removeCellEx(point);
  assert.equal(matrix.findCellEx(point), undefined);

  names.addEx(point, 'First');
  names.addEx(point, 'Second');
  assert.deepEqual(names.getNamesEx(point).sort(), ['First', 'Second']);
  names.removeEx(point, 'First');
  assert.deepEqual(names.getNamesEx(point), ['Second']);
  names.removeAllNames(point);
  assert.deepEqual(names.getNamesEx(point), []);

  names.addEx(point, 'Persisted');
  matrix.addCellEx(point);
  assert.deepEqual(coordinates(matrix.findCellEx(point)), expectedPoint);
  assert.deepEqual(names.getNamesEx(point).sort(), ['Persisted', 'Point']);
  assert.equal(sheet.rowCount, 0, 'point operations do not allocate worksheet rows');
  return book.xlsx.writeBuffer();
}

function check(book) {
  assert.deepEqual(book.definedNames.getNamesEx(point).sort(), ['Persisted', 'Point']);
  assert.deepEqual(
    coordinates(book.definedNames.getMatrix('Point').findCellEx(point)),
    expectedPoint,
  );
  assert.deepEqual(
    book.definedNames.getMatrix('Point').map((cell) => cell.address),
    ['A2'],
  );
  assert.equal(book.worksheets[0].rowCount, 0, 'transfers preserve the untouched worksheet');
}

let transfers = 0;
let secondReads = 0;
for (const Writer of libraries) {
  const bytes = await exercise(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    check(copy);
    transfers++;
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries) {
      check(await new Next.Workbook().xlsx.load(saved));
      secondReads++;
    }
  }
}
console.log(
  `Verified decimal-string matrix points across ${transfers} transfers and ${secondReads} second reads`,
);
