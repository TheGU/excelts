import ExcelTS, { Workbook, type Worksheet, type CellValue, type Row } from 'excelts';

const book: Workbook = new ExcelTS.Workbook();
const sheet: Worksheet = book.addWorksheet('Users');
sheet.columns = [{ header: 'ID', key: 'id', width: 12 }];
const row: Row = sheet.addRow({ id: 1 });
const value: CellValue = row.getCell('id').value;
sheet.addRow([value, false, null] as const);
const output: Promise<Uint8Array> = book.xlsx.writeBuffer();
void output;

// @ts-expect-error A numeric row requires a column.
sheet.getCell(1);
// @ts-expect-error Formula objects have no representation yet.
sheet.getCell('A1').value = { formula: '1+1' };
// @ts-expect-error The lookup can miss.
const missing: Worksheet = book.getWorksheet('missing');
void missing;
