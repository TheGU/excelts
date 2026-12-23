import {
  Workbook,
  ValueType,
  stream,
  type CellValue,
  type Cell,
  type Location,
  type Worksheet,
  type RowValues,
  type WorksheetState,
} from 'exceljs';
const workbook = new Workbook();
workbook.creator = 'Reports';
const sheet: Worksheet = workbook.addWorksheet('Orders');
const state: WorksheetState = 'visible';
sheet.state = state;
const sparse: RowValues = [];
sparse[4] = 'Item';
sheet.addRow(sparse);
sheet.addRows([
  [1, false],
  [2, true],
]);
sheet.spliceRows(2, 1, ['Note']);
sheet.getColumn('A').numFmt = '0.00';
const values: CellValue[] = [
  new Date(),
  { formula: 'A2*2', result: 2 },
  { text: 'Report', hyperlink: 'https://example.org' },
];
sheet.addRow(values);
sheet.getCell('D1').font = { name: 'Arial', bold: true };
sheet.getCell('D1').alignment = { horizontal: 'center', wrapText: true };
sheet.mergeCells('A6:C6');
const mergedRow = sheet.getRow(6);
const level: number | undefined = mergedRow.outlineLevel;
mergedRow.outlineLevel = undefined;
mergedRow.outlineLevel = level;
const labeled = sheet.getCell('A6');
labeled.sheetName = 'Draft';
const actualSheet: string = labeled.fullAddress.sheetName;
void actualSheet;
const populated: boolean = mergedRow.hasValues;
const counts: number[] = [
  sheet.rowCount,
  sheet.actualRowCount,
  sheet.columnCount,
  sheet.actualColumnCount,
  mergedRow.cellCount,
  mergedRow.actualCellCount,
];
const arrayRows: RowValues[] = sheet.getSheetValues();
const columnValues: ReadonlyArray<CellValue> = sheet.getColumn(2).values;
const rowValues: RowValues = mergedRow.values;
void [populated, counts, arrayRows, columnValues, rowValues];
sheet.eachRow((r, n) =>
  r.eachCell((c, col) => {
    if (n === 1 && col === 1) sheet.getCell('C3').value = c.value;
    void c.master.address;
  }),
);
sheet.getColumn(2).eachCell({ includeEmpty: true }, (c, n) => void [c.value, n]);
sheet.duplicateRow(6, 2, false);
sheet.unMergeCells('A6:C6');
sheet.eachRow({ includeEmpty: true }, (row, n) => {
  row.eachCell((cell, col) => {
    if (cell.type === ValueType.String) void [cell.text, n, col];
  });
});
const oldMatrix = workbook.definedNames.getMatrix('Totals');
workbook.definedNames.model = [
  { name: 'Totals', ranges: [] },
  { name: 'Totals', ranges: ['Orders!$C$2'] },
];
oldMatrix.addCell('Orders!A1');
const namedPoints: string[] = [];
workbook.definedNames.forEach((name, cell) => namedPoints.push(name + ' ' + cell.address));
workbook.definedNames.getMatrix('Totals').forEach((cell) => namedPoints.push(cell.address));
const reported: string[] = workbook.definedNames.getRanges(
  'Alias',
  workbook.definedNames.getMatrix('Totals'),
).ranges;
void reported;
const options: stream.xlsx.WorkbookStreamReaderOptions = {
  sharedStrings: 'cache',
  entries: 'emit',
};
await new stream.xlsx.WorkbookReader('data.xlsx', options).read();
const coordinates: [number | string, number | string][] = [
  ['2', 3],
  [2, '3'],
  ['2', '3'],
];
for (const [row, column] of coordinates) {
  sheet.getCell(row, column).value = 'Qty';
  void sheet.findCell(row, column)?.value;
}

// A wrapper may pass an optional column through to single-address lookups.
function lookup(addressOrRow: string, column?: number | string) {
  return sheet.getCell(addressOrRow, column);
}
void lookup('C2').address;
void lookup('2', 3).address;
void sheet.getCell('C2', undefined).address;

const clear: CellValue = undefined;
const cleared = sheet.getCell('H2');
cleared.value = clear;
const csvText: string = cleared.toCsvString();
void csvText;

// Passing a value through Location hides its extra sheet and point fields.
const qualified = { sheetName: sheet.name, top: 3, left: 1, bottom: 3, right: 1 };
const names = workbook.definedNames;
function addRange(location: string | Location) {
  names.addEx(location, 'TotalValue');
  const matrix = names.getMatrix('TotalValue');
  matrix.addCellEx(location);
  matrix.findSheet(location, false);
}
function editPoint(location: string | Location, rows: Cell[][]) {
  const matrix = names.getMatrix('Scratch');
  matrix.getCellEx(location);
  matrix.findCellEx(location, false);
  matrix.findSheetRow(rows, location, true);
  matrix.removeCellEx(location);
  names.removeEx(location, 'Scratch');
  names.removeAllNames(location);
}
function removeName(location: string | Location) {
  names.remove(location, 'Scratch');
}
addRange(qualified);
const separatePoint = { ...qualified, top: 4, bottom: 4, row: 4, col: 1, address: 'A4' };
editPoint(separatePoint, []);
removeName('Orders!A4');
const namedAddress: string | undefined = workbook.definedNames
  .getMatrix('TotalValue')
  .findCell('Orders!A3')?.address;
const missingColumn: number | undefined = sheet.getColumnKey('pending')?.number;
const firstField: string | undefined = sheet.getTable('Inventory')?.getColumn(0).name;
void [namedAddress, missingColumn, firstField];
