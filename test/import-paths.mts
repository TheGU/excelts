import ExcelTS, { Workbook } from '@thegu/excelts/dist/es5';
import { ModelContainer, type Worksheet } from '@thegu/excelts/dist/es5/index.js';

const book: ExcelTS.Workbook = new Workbook();
const sheet: Worksheet = book.addWorksheet('Report');
sheet.getCell('A1').value = 42;
new ModelContainer(book.model);
// @ts-expect-error sheet names must be strings
book.addWorksheet(42);
