import Excel = require('exceljs');
const book: Excel.Workbook = new Excel.Workbook();
const tab: Excel.Worksheet = book.addWorksheet();
tab.getCell('A1').value = 'value';
const cell: Excel.Cell = tab.getCell(1, 1);
const value: Excel.CellValue = cell.value;
tab.addRow([value]);
void book.xlsx.writeFile('out.xlsx');
