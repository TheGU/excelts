// A whole-grid name must remain a small collection of rectangles.
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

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

const bytes = await book.xlsx.writeBuffer();
const copy = await new Workbook().xlsx.load(bytes);
assert.equal(copy.getWorksheet('Data').rowCount, 0);
const result = copy.definedNames.getMatrix('FullGrid');
assert.equal(result.findCell('Data!E1048576'), undefined);
assert.equal(result.findCell('Data!AP1048576'), undefined);
assert.equal(result.findCell('Data!AO1048576').address, 'AO1048576');
assert.equal(result.findCell('Data!XFD1048575').address, 'XFD1048575');
assert.equal(copy.definedNames.getRanges('FullGrid').ranges.length, 3);
console.log(process.version, 'verified full-grid edits and reload in', bytes.length, 'XLSX bytes');
