import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Columns');

worksheet.columns = [
  { header: 'Id', key: 'id', width: 10 },
  { header: 'Name', key: 'name', width: 32 },
  { header: 'D.O.B.', key: 'DOB', width: 10, outlineLevel: 1 },
];

worksheet.eachColumnKey((column, key) => {
  if (column) void [column.number, String(key)];
});

const idColumn: Excel.Column = worksheet.getColumn('id');
const nameColumn: Excel.Column = worksheet.getColumn('B');
const dobColumn: Excel.Column = worksheet.getColumn(3);
const sameFormat: boolean = idColumn.equivalentTo(nameColumn);
const description: string = idColumn.toString();
void [sameFormat, description];

dobColumn.header = 'Date of Birth';
dobColumn.header = ['Date of Birth', 'A.K.A. D.O.B.'];
const labels: string[] = ['Period', 'Total'];
idColumn.header = labels;
idColumn.headers.push('Notes');
labels[0] = 'Updated';
idColumn.header = labels;
dobColumn.key = 'dob';
dobColumn.width = 15;
dobColumn.hidden = true;

const amountStyle = { font: { bold: true, italic: false }, numFmt: '0.0' };
worksheet.getColumn(4).defn = { key: 'amount', header: 'Amount', style: amountStyle };
amountStyle.font.italic = true;
amountStyle.numFmt = '0.00';
worksheet.getCell('D2').value = 2;
worksheet.getColumn(4).outlineLevel = 0;
worksheet.getColumn(5).outlineLevel = 1;
const fourthCollapsed: boolean = worksheet.getColumn(4).collapsed;
const fifthCollapsed: boolean = worksheet.getColumn(5).collapsed;

dobColumn.eachCell((cell: Excel.Cell, rowNumber: number) => {
  void [cell, rowNumber];
});
dobColumn.eachCell({ includeEmpty: true }, (cell: Excel.Cell, rowNumber: number) => {
  void [cell, rowNumber];
});

worksheet.getColumn(6).values = [1, 2, 3, 4, 5];
worksheet.getColumn(6).values = [undefined, , 30, null];
const sparseValues: (number | undefined)[] = [];
sparseValues[2] = 2;
sparseValues[3] = 3;
sparseValues[5] = 5;
sparseValues[7] = 7;
sparseValues[11] = 11;
worksheet.getColumn(7).values = sparseValues;

worksheet.spliceColumns(3, 2);
const newCol3Values: number[] = [1, 2, 3, 4, 5];
const newCol4Values: string[] = ['one', 'two', 'three', 'four', 'five'];
worksheet.spliceColumns(3, 1, newCol3Values, newCol4Values);

void [idColumn, nameColumn, fourthCollapsed, fifthCollapsed];

const resetSheet = workbook.addWorksheet('Reset');
const resetColumn = resetSheet.getColumn(1);
resetColumn.defn = { key: 'item', header: 'Item', hidden: true };
for (const empty of [null, undefined, false, 0, ''] as const) resetColumn.defn = empty;
resetSheet.addRow({ item: 'kept' });
resetColumn.defn = {};

const keys: Excel.Worksheet = workbook.addWorksheet('Keys');
keys.columns = [{ key: 'first' }, { key: 'later' }];
keys.setColumnKey('alias', keys.getColumn(2));
keys.deleteColumnKey('first');
keys.setColumnKey('later', keys.getColumn(1));
keys.model = keys.model;
const target: Excel.Column | undefined = keys.getColumnKey('alias');
const imported: Excel.Row = keys.addRow({ first: 'ignored', later: 'left', alias: 'right' });
const aliasCell: Excel.Cell = imported.getCell('alias');
void [target, aliasCell];

const priority = workbook.addWorksheet('Priority');
const code = priority.getColumn(1);
code.key = 'code';
priority.setColumnKey('alias', code);
code.key = code.key;
code.defn = code.defn;
priority.addRow({ code: 'original', alias: 'alias' });
priority.spliceColumns(1, 1, ['new']);
priority.addRow({ code: 'retained' });
const retained: Excel.Column | undefined = priority.getColumnKey('alias');
void retained;
priority.getColumn(1).key = 'moved';
priority.spliceColumns(1, 0, ['new']);
priority.addRow({ moved: 1, alias: 2 });

const direct = workbook.addWorksheet('Direct');
direct.getCell('D2').value = 'last';
const directHandles = direct.columns;
const fourthHandle = directHandles[3];
if (fourthHandle) fourthHandle.width = 18;
direct.addRow([1, 2, 3, 4, 5, 6]);
const directLength: number = directHandles.length;
void directLength;
const handles: number = priority.columns.length;
const occupied: number = priority.actualColumnCount;
const lastDataColumn: Excel.Column | undefined = priority.lastColumn;
void [handles, occupied, lastDataColumn];

const decimals: Excel.Worksheet = workbook.addWorksheet('Decimals');
decimals.getColumn(4).key = '3';
decimals.addRow({ 3: 'keyed' });
const positioned: Excel.Cell = decimals.getCell(1, '3');
positioned.value = 'coordinate';
const byName: Excel.Cell = decimals.getRow(1).getCell('3');
const byNumber: Excel.Cell = decimals.getCell('1', '3');
void [byName, byNumber];

// Definitions built up as partial columns before they are assigned.
const partialColumns: Partial<Excel.Column>[] = [{ header: 'A', key: 'a', width: 10 }];
partialColumns.push({ header: 'B', style: { numFmt: '0' } });
worksheet.columns = partialColumns;
const partialCell: Partial<Excel.Cell> = { value: 3 };
void partialCell;
