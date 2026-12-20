import * as Excel from 'exceljs';

const book = new Excel.Workbook();
const worksheet = book.addWorksheet('Report', { views: [{ state: 'frozen', ySplit: 1 }] });
book.definedNames.add('Report!D2');
const options: Excel.TableProperties = {
  name: 'Orders',
  ref: 'A1',
  totalsRow: true,
  columns: [{ name: 'SKU' }, { name: 'Quantity', totalsRowFunction: 'sum' }],
  rows: [
    ['Small', 2],
    ['Large', 3],
  ],
};
const table: Excel.Table = worksheet.addTable(options);
table.addRow(['Medium', 9]);
table.getColumn(1).name = 'Units';
table.commit();
const cell = worksheet.getCell('B2');
cell.note = 'Whole numbers only';
cell.dataValidation = { type: 'whole', operator: 'greaterThan', formulae: [0], allowBlank: true };
cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDDDDD' } };
cell.font = { bold: true, color: { argb: 'FF000000' } };
cell.numFmt = '#,##0';
cell.name = 'UnitsOrdered';
worksheet.addConditionalFormatting({
  ref: 'B2:B4',
  rules: [
    {
      type: 'expression',
      priority: 1,
      formulae: ['B2>5'],
      style: { font: { bold: true } },
    },
  ],
});
worksheet.getCell('D2').value = { richText: [{ text: 'Status', font: { bold: true } }] };
const image = book.addImage({ extension: 'png', base64: 'aW1hZ2U=' });
worksheet.addImage(image, 'F1:G3');
worksheet.headerFooter.oddHeader = '&COrders';
await worksheet.protect('test', { spinCount: 1, sort: true });
await book.xlsx.writeFile('report.xlsx', { useStyles: true, useSharedStrings: true });
