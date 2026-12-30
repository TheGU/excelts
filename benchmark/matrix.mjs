// A whole-grid name must remain a small collection of rectangles.
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

const book = new Workbook();
const sheet = book.addWorksheet('Data');
book.definedNames.add('Data!A1:XFD1048576', 'FullGrid');
const matrix = book.definedNames.getMatrix('FullGrid');
const row = matrix.findSheet('Data!A1')[1048576];
assert.equal(Object.keys(row).length, 16384);
delete row[5];
row.length = 42;
assert.equal(Object.keys(row).length, 40);
assert.equal(sheet.rowCount, 0);

const region = book.definedNames.getMatrix('Region');
region.template = { tag: { source: 'local' } };
region.addCell('Data!A1:XFD1048576');
assert.equal(region.findCell('Data!XFD1048576').tag, undefined);
region.removeCellEx('Data!XFD1048576');
const corner = region.getCell('Data!XFD1048576');
assert.equal(corner.tag.source, 'local');
assert.notEqual(corner.tag, region.template.tag);
const grid = region.findSheet('Data!A1');
delete grid[2];
grid.length = 5;
grid[3] = [undefined, { sheetName: 'Data', row: 3, col: 1, address: 'A3' }];
assert.deepEqual(Object.keys(grid), ['1', '3', '4']);
assert.equal(sheet.rowCount, 0);

const bytes = await book.xlsx.writeBuffer();
const copy = await new Workbook().xlsx.load(bytes);
assert.equal(copy.getWorksheet('Data').rowCount, 0);
assert.deepEqual(copy.definedNames.getRanges('Region').ranges.sort(), [
  'Data!$A$1:$XFD$1',
  'Data!$A$3:$A$4',
  'Data!$B$4:$XFD$4',
]);
const result = copy.definedNames.getMatrix('FullGrid');
assert.equal(result.findCell('Data!E1048576'), undefined);
assert.equal(result.findCell('Data!AP1048576'), undefined);
assert.equal(result.findCell('Data!AO1048576').address, 'AO1048576');
assert.equal(result.findCell('Data!XFD1048575').address, 'XFD1048575');
assert.equal(copy.definedNames.getRanges('FullGrid').ranges.length, 3);
console.log(process.version, 'verified full-grid edits and reload in', bytes.length, 'XLSX bytes');

// Enumerate registrations without walking the millions of covered positions.
const registryBook = new Workbook();
const data = registryBook.addWorksheet('Data');
const { definedNames } = registryBook;
const registry = definedNames.matrixMap;
for (let i = 0; i < 10000; i++) definedNames.add('Data!A1:A1048576', 'Area_' + i);
const keys = Object.keys(registry);
assert.equal(keys.length, 10000);
for (let i = 0; i < keys.length; i += 100) {
  const matrix = registry[keys[i]];
  assert.deepEqual(Object.keys(matrix.sheets), ['Data']);
  const grid = matrix.sheets.Data;
  assert.equal(grid[1048576][1].address, 'A1048576');
}
assert.equal(data.rowCount, 0);
console.log(process.version, 'verified 100 last-row lookups across', keys.length, 'named columns');
