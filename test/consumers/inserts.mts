import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Inserts');
worksheet.columns = [
  { header: 'Id', key: 'id', width: 10 },
  { header: 'Name', key: 'name', width: 32 },
  { header: 'D.O.B.', key: 'dob', width: 10 },
];

declare const input: unknown[];
declare const batch: unknown[][];
const dynamicSheet = workbook.addWorksheet('Imported');
const appended: Excel.Row = dynamicSheet.addRow(input);
const inserted: Excel.Row = dynamicSheet.insertRow(1, input, 'i');
const appendedRows: Excel.Row[] = dynamicSheet.addRows(batch);
const importedBatch: Excel.Row[] = dynamicSheet.insertRows(2, batch, 'o');
dynamicSheet.addRows(input);
dynamicSheet.insertRows(2, input);
void [appended, inserted, appendedRows, importedBatch];

const fixedDate: Date = new Date(2000, 0, 1);
const sparseValues: (Excel.CellValue | undefined)[] = [];
sparseValues[1] = 4;
sparseValues[5] = 'Kyle';
sparseValues[9] = fixedDate;
const keyedValue: Record<string, Excel.CellValue> = {
  id: 6,
  name: 'Barbara',
  dob: fixedDate,
};
const rowValues: (Excel.CellValue[] | Record<string, Excel.CellValue>)[] = [
  [5, 'Bob', fixedDate],
  keyedValue,
];

const insertedKeyed: Excel.Row = worksheet.insertRow(1, {
  id: 1,
  name: 'John Doe',
  dob: fixedDate,
});
const insertedContiguous: Excel.Row = worksheet.insertRow(1, [3, 'Sam', fixedDate]);
const insertedSparse: Excel.Row = worksheet.insertRow(1, sparseValues);
const insertedInherited: Excel.Row = worksheet.insertRow(1, sparseValues, 'i');
const insertedOriginal: Excel.Row = worksheet.insertRow(1, sparseValues, 'o');
const insertedNone: Excel.Row = worksheet.insertRow(1, sparseValues, 'n');
const insertedIncluded: Excel.Row = worksheet.insertRow(1, sparseValues, 'i+');
const insertedOriginalIncluded: Excel.Row = worksheet.insertRow(1, sparseValues, 'o+');

const insertedRows: Excel.Row[] = worksheet.insertRows(1, rowValues);
const insertedRowsInherited: Excel.Row[] = worksheet.insertRows(1, rowValues, 'i');
const insertedRowsInheritedIncluded: Excel.Row[] = worksheet.insertRows(1, rowValues, 'i+');
const insertedRowsOriginal: Excel.Row[] = worksheet.insertRows(1, rowValues, 'o');
const insertedRowsOriginalIncluded: Excel.Row[] = worksheet.insertRows(1, rowValues, 'o+');
const insertedRowsNone: Excel.Row[] = worksheet.insertRows(1, rowValues, 'n');

const horizontal = workbook.addWorksheet('Horizontal');
horizontal.getCell('D3').value = 'Title';
horizontal.mergeCells('D3:F3');
horizontal.getRow(3).splice(1, 1);
const horizontalTitle: Excel.Cell = horizontal.getCell('E3').master;
void horizontalTitle;

const cutRows: void = worksheet.spliceRows(4, 3);
const replacedRows: void = worksheet.spliceRows(
  3,
  1,
  [1, 2, 3, 4, 5],
  ['one', 'two', 'three', 'four', 'five'],
);
const row: Excel.Row = worksheet.getRow(3);
const cutCells: void = row.splice(3, 2);
const replacedCells: void = row.splice(4, 1, 'new value 1', 'new value 2');

void [
  insertedKeyed,
  insertedContiguous,
  insertedSparse,
  insertedInherited,
  insertedOriginal,
  insertedNone,
  insertedIncluded,
  insertedOriginalIncluded,
  insertedRows,
  insertedRowsInherited,
  insertedRowsInheritedIncluded,
  insertedRowsOriginal,
  insertedRowsOriginalIncluded,
  insertedRowsNone,
  cutRows,
  replacedRows,
  cutCells,
  replacedCells,
];

const merged = workbook.addWorksheet('Merged');
merged.mergeCells('B2:C3');
merged.getCell('B2').value = 'heading';
merged.insertRows(2, [['first'], ['second']]);
merged.getRow(2).height = 29;
const retainedHeight: number | undefined = merged.insertRow(2, ['new'], 'n').height;
merged.spliceRows(2, 1);
void retainedHeight;
const movedMaster: Excel.Cell = merged.getCell('C5').master;
merged.duplicateRow(1, 1, true);
merged.spliceRows(1, 2, ['new']);
const shiftedTitle: Excel.Cell = merged.getCell('C5').master;
merged.spliceColumns(1, 0, ['new']);
const movedColumn: Excel.Cell = merged.getCell('D5').master;
void [movedMaster, shiftedTitle, movedColumn];

const duplicates = workbook.addWorksheet('Copies');
duplicates.addRow([1]).getCell(1).font = { size: 12 };
duplicates.duplicateRow(1, 2, false);
const duplicateCell = duplicates.getCell('A2');
if (duplicateCell.font) duplicateCell.font.size = 18;
duplicateCell.style = { numFmt: '0.00' };

const movedStyle = duplicates.getCell('A3').style;
duplicates.spliceRows(2, 0, ['new']);
duplicates.spliceColumns(1, 0, ['prefix']);
movedStyle.numFmt = '0.000';
duplicates.getRow(4).splice(1, 1);

const spreadSheet = workbook.addWorksheet('Rest arguments');
const cells: (Excel.CellValue | undefined)[] = [
  42,
  undefined,
  false,
  fixedDate,
  { formula: '7+1', result: 8 },
];
const block: (Excel.CellValue | undefined)[][] = [cells, ['next']];
const spliceRow: void = spreadSheet.getRow(1).splice(1, 0, ...cells);
const spliceRows: void = spreadSheet.spliceRows(2, 0, ...block);
const spliceColumns: void = spreadSheet.spliceColumns(2, 0, ...block);
void [spliceRow, spliceRows, spliceColumns];

// Imported arrays may have a known shape before their cell types are known.
function spliceImported(values: unknown[], records: unknown[][]): void {
  spreadSheet.getRow(1).splice(1, 0, ...values);
  spreadSheet.spliceRows(2, 0, ...records);
  spreadSheet.spliceColumns(2, 0, ...records);
}
spliceImported(cells, block);

const linked = workbook.addWorksheet('Linked cells');
const master = linked.getCell('C2');
master.value = 'title';
linked.getCell('E3').merge(master, true);
linked.duplicateRow(3, 2, true);
const copied: Excel.CellValue = linked.getCell('E4').value;
void copied;

const adjacent = workbook.addWorksheet('Direct rectangle');
const topLeft: Excel.Cell = adjacent.getCell('B2');
topLeft.value = 'title';
for (const address of ['C2', 'B3', 'C3']) adjacent.getCell(address).merge(topLeft);
const linkedMaster: Excel.Cell = adjacent.getCell('C3').master;
const linkedModel: Excel.WorksheetModel = adjacent.model;
const transferSheet = new Excel.Workbook().addWorksheet('Direct rectangle');
transferSheet.model = linkedModel;
const transferMaster: Excel.Cell = transferSheet.getCell('C3').master;
void [linkedMaster, transferMaster];

const walkSheet: Excel.Worksheet = workbook.addWorksheet('Walk');
const walkRow: Excel.Row = walkSheet.addRow(['a', null, 'c', null, 'e']);
walkRow.eachCell((cell: Excel.Cell, column: number) => {
  if (column === 1) walkRow.splice(2, 0, cell.value);
});
walkRow.eachCell({ includeEmpty: true }, (cell, column) => {
  if (column === 1) walkSheet.spliceColumns(2, 1, [cell.value]);
});

const mergeWalk = workbook.addWorksheet('MergeWalk');
mergeWalk.getCell('B1').value = 'first';
mergeWalk.getCell('B5').value = 'last';
mergeWalk.getColumn(2).eachCell((cell: Excel.Cell, row: number) => {
  if (row === 1) mergeWalk.mergeCells('B2:B4');
  const anchor: Excel.Cell = cell.master;
  void anchor;
});
mergeWalk.eachRow({ includeEmpty: true }, (row, index) => {
  if (index === 1) mergeWalk.unMergeCells('B2:B4');
  const current: Excel.Cell = row.getCell(2);
  void current;
});

const insertRead = new Excel.Workbook().addWorksheet('InsertRead');
insertRead.columns = [{ key: 'label' }];
insertRead.addRows([['top'], ['bottom']]);
const readRows: Excel.Row[] = insertRead.insertRows(2, [
  ['first'],
  {
    get label(): string {
      const previous: Excel.Cell = insertRead.getRow(2).getCell(1);
      return String(previous.value) + ' second';
    },
  },
]);
void readRows;

const insertAppend = new Excel.Workbook().addWorksheet('InsertAppend');
insertAppend.columns = [{ key: 'label' }];
insertAppend.addRows([['top'], ['bottom']]);
let nestedRow: Excel.Row | undefined;
const outerRow: Excel.Row = insertAppend.insertRow(2, {
  get label() {
    nestedRow ??= insertAppend.addRow(['inner']);
    return 'outer';
  },
});
void outerRow;

const modelWalk = new Excel.Workbook().addWorksheet('ModelWalk');
const nextSheet = new Excel.Workbook().addWorksheet('ModelWalk');
modelWalk.getCell('A1').value = 'first';
nextSheet.getCell('A2').value = 'replacement';
modelWalk.eachRow((row: Excel.Row, n: number) => {
  if (n === 1) modelWalk.model = nextSheet.model;
  const previous: Excel.Cell = row.getCell(1);
  void previous;
});
