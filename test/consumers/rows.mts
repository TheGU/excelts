import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Rows');
worksheet.columns = [
  { header: 'Id', key: 'id', width: 10 },
  { header: 'Name', key: 'name', width: 32 },
  { header: 'D.O.B.', key: 'dob', width: 10 },
];

interface Item {
  readonly sku: string;
  qty: number;
  active?: boolean;
  at: Date;
}
declare const item: Item;
declare const importedRecord: Record<string, unknown>;
declare const items: Item[];
declare const importedRecords: Record<string, unknown>[];
declare const itemBatch: (Item | Excel.CellValue[])[];
declare const recordBatch: (Record<string, unknown> | unknown[])[];
const keyed = workbook.addWorksheet('Keyed');
keyed.columns = [{ key: 'sku' }, { key: 'qty' }, { key: 'active' }, { key: 'at' }];
const firstItem: Excel.Row = keyed.addRow(item);
const otherItem: Excel.Row = keyed.insertRow(1, item, 'i');
keyed.addRow(importedRecord);
keyed.insertRow(2, importedRecord);
keyed.addRows(items);
keyed.insertRows(1, items);
keyed.addRows(importedRecords);
keyed.insertRows(2, importedRecords);
const itemRows: Excel.Row[] = keyed.addRows(itemBatch);
const batchRows: Excel.Row[] = keyed.insertRows(2, itemBatch, 'o');
keyed.addRows(recordBatch);
keyed.insertRows(2, recordBatch);
void [firstItem, otherItem, itemRows, batchRows];

const requestedRow: Excel.Row = worksheet.getRow(5);
const requestedRows: Excel.Row[] | undefined = worksheet.getRows(5, 2);
const invalidLengthRows: Excel.Row[] | undefined = worksheet.getRows(5, 0);
const lastEditableRow: Excel.Row | undefined = worksheet.lastRow;
requestedRow.height = 42.5;
requestedRow.hidden = true;
worksheet.getRow(4).outlineLevel = 0;
worksheet.getRow(5).outlineLevel = 1;
const fourthCollapsed: boolean = worksheet.getRow(4).collapsed;
const fifthCollapsed: boolean = worksheet.getRow(5).collapsed;

requestedRow.getCell(1).value = 5;
requestedRow.getCell('name').value = 'Zeb';
requestedRow.getCell('C').value = new Date(2000, 0, 1);
worksheet.getCell('E4').value = 'Kyle';
const sparseKyleValues = worksheet.getRow(4).values;
const kyleValue: Excel.CellValue | undefined = Array.isArray(sparseKyleValues)
  ? sparseKyleValues[5]
  : undefined;

const contiguousRow: Excel.Row = worksheet.getRow(6);
contiguousRow.values = [1, 2, 3];
const contiguousFirstCell: Excel.CellValue = contiguousRow.getCell(1).value;
const contiguousSecondCell: Excel.CellValue = contiguousRow.getCell(2).value;
const contiguousThirdCell: Excel.CellValue = contiguousRow.getCell(3).value;

const sparseRow: Excel.Row = worksheet.getRow(7);
const sparseValues: (number | string | undefined)[] = [];
sparseValues[5] = 7;
sparseValues[10] = 'Hello, World!';
sparseRow.values = sparseValues;
const sparseFirstCell: Excel.CellValue = sparseRow.getCell(1).value;
const sparseFifthCell: Excel.CellValue = sparseRow.getCell(5).value;
const sparseTenthCell: Excel.CellValue = sparseRow.getCell(10).value;

const keyedRow: Excel.Row = worksheet.getRow(8);
keyedRow.values = { id: 13, name: 'Thing 1', dob: new Date(2001, 1, 3) };
keyedRow.addPageBreak();

worksheet.eachRow((row: Excel.Row, rowNumber: number) => {
  void [row.values, rowNumber];
});
worksheet.eachRow({ includeEmpty: true }, (row: Excel.Row, rowNumber: number) => {
  void [row.values, rowNumber];
});
keyedRow.eachCell((cell: Excel.Cell, colNumber: number) => {
  void [cell.value, colNumber];
});
keyedRow.eachCell({ includeEmpty: true }, (cell: Excel.Cell, colNumber: number) => {
  void [cell.value, colNumber];
});
keyedRow.commit();
const rowSize: number = keyedRow.cellCount;
const numValues: number = keyedRow.actualCellCount;

worksheet.addRow({ id: 1, name: 'John Doe', dob: new Date(1970, 1, 1) });
worksheet.addRow({ id: 2, name: 'Jane Doe', dob: new Date(1965, 1, 7) });
worksheet.addRow([3, 'Sam', new Date(2002, 2, 4)]);
const addedSparseValues: (number | string | Date | undefined)[] = [];
addedSparseValues[1] = 4;
addedSparseValues[5] = 'Kyle';
addedSparseValues[9] = new Date(2003, 3, 5);
worksheet.addRow(addedSparseValues);
const inheritedRow: Excel.Row = worksheet.addRow(addedSparseValues, 'i');

const rowsToAdd: (Excel.CellValue[] | Record<string, Excel.CellValue>)[] = [
  [5, 'Bob', new Date(2004, 4, 6)],
  { id: 6, name: 'Barbara', dob: new Date(2005, 5, 7) },
];
const addedRows: Excel.Row[] = worksheet.addRows(rowsToAdd);
const styledRows: Excel.Row[] = worksheet.addRows(rowsToAdd, 'i');
worksheet.addRows(rowsToAdd, 'i+');

void [
  requestedRows,
  invalidLengthRows,
  lastEditableRow,
  fourthCollapsed,
  fifthCollapsed,
  kyleValue,
  contiguousFirstCell,
  contiguousSecondCell,
  contiguousThirdCell,
  sparseFirstCell,
  sparseFifthCell,
  sparseTenthCell,
  rowSize,
  numValues,
  inheritedRow,
  addedRows,
  styledRows,
];

const appendSheet = new Excel.Workbook().addWorksheet('Append');
appendSheet.columns = [{ key: 'label' }];
let written = false;
const outerRows: Excel.Row[] = appendSheet.addRows([
  {
    get label() {
      if (!written) {
        written = true;
        appendSheet.addRow(['inner']);
      }
      return 'outer';
    },
  },
  ['after'],
]);
void outerRows;
