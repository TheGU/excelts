import Excel from 'exceljs';

const book: Excel.Workbook = new Excel.Workbook();
const sheet: Excel.Worksheet = book.addWorksheet('Orders');
sheet.columns = [{ key: 'qty', header: 'Units', width: 12 }];
const row: Excel.Row = sheet.addRow({ qty: 3 });
const cell: Excel.Cell = row.getCell('qty');
const value: Excel.CellValue = cell.value;
cell.value = { formula: 'SUM(B1:B5)', result: 5 };
const view: Partial<Excel.WorksheetView> = { state: 'frozen', ySplit: 1 };
sheet.views = [view];
sheet.getCell('B2').value = { text: 'Sales', hyperlink: "#'Orders'!A1" };
const target: Excel.ValueType = Excel.ValueType.Hyperlink;
if (sheet.getCell('B2').type === target) sheet.getCell('B2').value = value;
const data: Excel.Buffer = await book.xlsx.writeBuffer();
const loaded: Excel.Workbook = await new Excel.Workbook().xlsx.load(data);
loaded.eachSheet((tab: Excel.Worksheet) =>
  tab.eachRow((record: Excel.Row) => record.eachCell((item: Excel.Cell) => void item.text)),
);
const csv: Excel.Csv = loaded.csv;
await csv.writeBuffer({ sheetName: 'Orders' });
const writer: Excel.stream.xlsx.WorkbookWriter = new Excel.stream.xlsx.WorkbookWriter({
  filename: 'out.xlsx',
});
writer.addWorksheet('Log').addRow(['data']).commit();
await writer.commit();
const reader: Excel.stream.xlsx.WorkbookReader = new Excel.stream.xlsx.WorkbookReader('out.xlsx', {
  styles: 'cache',
});
for await (const tab of reader) for await (const r of tab) void r.number;
