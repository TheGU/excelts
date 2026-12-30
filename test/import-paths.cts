import ExcelTS = require('@thegu/excelts/dist/es5/index.js');
import Legacy = require('@thegu/excelts/dist/es5');

const writer = new ExcelTS.stream.xlsx.WorkbookWriter();
writer.addWorksheet('Report').addRow(['Total', 42]);
const book: Legacy.Workbook = new ExcelTS.Workbook();
book.addWorksheet('Report');
// @ts-expect-error sheet names must be strings
book.addWorksheet(false);
