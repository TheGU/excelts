import Readable = require('@thegu/excelts/dist/excelts.js');
import Minified = require('@thegu/excelts/dist/excelts.min.js');
import Bare = require('@thegu/excelts/dist/excelts.bare.js');
import BareMin = require('@thegu/excelts/dist/excelts.bare.min.js');

const book: Readable.Workbook = new Minified.Workbook();
const sheet: Bare.Worksheet = book.addWorksheet('Report');
const cell: BareMin.Cell = sheet.getCell('A1');
cell.value = 'Total';
void book.xlsx.writeBuffer();
// @ts-expect-error sheet names must be strings
new BareMin.Workbook().addWorksheet(42);
