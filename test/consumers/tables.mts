import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Tables');

declare const importedRow: unknown[];
declare const importedCells: unknown[][];
const importedSheet = workbook.addWorksheet('Imported');
const optionsFromFile: Excel.TableProperties = {
  name: 'FromFile',
  ref: 'A1',
  columns: [{ name: 'Item' }],
  rows: importedCells,
};
const fromFile: Excel.Table = importedSheet.addTable(optionsFromFile);
fromFile.addRow(importedRow);
fromFile.addColumn({ name: 'Qty' }, importedRow, 1);
fromFile.commit();
importedSheet.addTable({ ...optionsFromFile, name: 'More', ref: 'E1', rows: importedCells });

const sparse: Excel.CellValue[] = ['left', , 'right'];
const sparseTable = workbook.addWorksheet('Sparse').addTable({
  name: 'SparseItems',
  ref: 'A1',
  columns: [{ name: 'First' }, { name: 'Qty' }, { name: 'Last' }],
  rows: [sparse],
});
sparseTable.addRow(['more', , 8]);
sparseTable.addRow(['short']);
sparseTable.addRow([]);
sparseTable.addColumn({ name: 'Extra' }, [1], 0);
sparseTable.commit();

const totalsFunctions = [
  'none',
  'average',
  'countNums',
  'count',
  'max',
  'min',
  'stdDev',
  'var',
  'sum',
  'custom',
] satisfies readonly NonNullable<Excel.TableColumnProperties['totalsRowFunction']>[];
const totalsColumns: Excel.TableColumnProperties[] = totalsFunctions.map((totalsRowFunction) => ({
  name: totalsRowFunction,
  totalsRowFunction,
  ...(totalsRowFunction === 'custom' ? { totalsRowFormula: 'SUM(I2:I2)' } : {}),
}));
workbook.addWorksheet('Totals').addTable({
  name: 'EveryTotal',
  ref: 'A1',
  totalsRow: true,
  columns: totalsColumns,
  rows: [[1, 2, 3, 4, 5, 6, 7, 8, 9, 10]],
});

const appearance: Excel.TableStyleProperties = {
  theme: 'TableStyleDark3',
  showRowStripes: true,
  showFirstColumn: false,
  showLastColumn: true,
  showColumnStripes: false,
};

// Table creation, with every column option shown in the README example.
worksheet.addTable({
  name: 'MyTable',
  ref: 'A1',
  headerRow: true,
  totalsRow: true,
  style: appearance,
  columns: [
    { name: 'Date', totalsRowLabel: 'Totals:', filterButton: true },
    { name: 'Amount', totalsRowFunction: 'sum', filterButton: false },
  ],
  rows: [
    [new Date('2019-07-20'), 70.1],
    [new Date('2019-07-21'), 70.6],
    [new Date('2019-07-22'), 70.1],
  ],
});

const foundTable: Excel.Table | undefined = worksheet.getTable('MyTable');
if (!foundTable) throw new Error('Expected the table to exist');
const table: Excel.Table = foundTable;
const tableName: string = table.name;
const displayName: string = table.displayName;
const reference: string = table.ref;
const headerRow: boolean = table.headerRow;
const totalsRow: boolean = table.totalsRow;
const style: Excel.TableStyleProperties = table.style;
const columns: readonly Excel.TableColumnProperties[] = table.columns;
const rows: readonly (readonly Excel.CellValue[])[] = table.rows;
void [tableName, displayName, reference, headerRow, totalsRow, style, columns, rows];

// Header and totals toggles and table relocation.
table.headerRow = true;
table.totalsRow = false;
table.commit();
table.ref = 'D4';
table.commit();
appearance.showColumnStripes = true;
void workbook.xlsx.writeBuffer();

// Row removal, indexed insertion, append and commit.
table.removeRows(0, 2);
table.addRow([new Date('2019-08-05'), 5, 'Mid'], 5);
table.addRow([new Date('2019-08-10'), 10, 'End']);
table.commit();

// Column removal, indexed insertion, and the added column's complete options.
table.removeColumns(1, 1);
type ReadmeColumn = Excel.TableColumnProperties & {
  totalsRowResult?: Excel.CellValue;
};
const addedColumn: ReadmeColumn = {
  name: 'Letter',
  totalsRowFunction: 'custom',
  totalsRowFormula: 'ROW()',
  totalsRowResult: 6,
  filterButton: true,
};
table.addColumn(addedColumn, ['a', 'b', 'c', 'd'], 2);
table.commit();

// Live column wrapper properties and their commit effect.
type EditableColumn = Excel.TableColumn & {
  style?: { font?: { bold?: boolean; name?: string } };
  totalsRowResult?: Excel.CellValue;
};
const column: EditableColumn = table.getColumn(1);
column.name = 'Code';
column.filterButton = true;
column.style = { font: { bold: true, name: 'Comic Sans MS' } };
column.totalsRowLabel = 'Totals';
column.totalsRowFunction = 'custom';
column.totalsRowFormula = 'ROW()';
column.totalsRowResult = 10;
table.commit();

const totalFunction: Excel.TableColumnProperties['totalsRowFunction'] = column.totalsRowFunction;
const totalFormula: string | undefined = column.totalsRowFormula;
const totalResult: Excel.CellValue | undefined = column.totalsRowResult;
void [totalFunction, totalFormula, totalResult];

const pendingTotal: EditableColumn = table.getColumn(1);
pendingTotal.totalsRowFunction = 'none';
pendingTotal.totalsRowResult = 0;
table.commit();
pendingTotal.totalsRowFunction = 'sum';
table.commit();

const styledQuantity = { name: 'Qty', style: { font: { bold: true }, numFmt: '0.00' } };
const sharedBook = new Excel.Workbook();
for (const name of ['One', 'Two']) {
  sharedBook.addWorksheet(name).addTable({
    name: 'Items' + name,
    ref: 'A1',
    style: appearance,
    columns: [styledQuantity],
    rows: [[1]],
  });
}
const firstSheet = sharedBook.getWorksheet('One')!;
firstSheet.addConditionalFormatting({
  ref: 'A2',
  rules: [{ type: 'expression', formulae: ['A2>0'], priority: 1, style: styledQuantity.style }],
});
await sharedBook.xlsx.writeBuffer();
const sharedCopy = new Excel.Workbook();
sharedCopy.model = structuredClone(sharedBook.model);
const copiedItems = sharedCopy.getWorksheet('One')?.getTable('ItemsOne');
if (!copiedItems) throw new Error('Missing copied table');
const copiedQuantity: EditableColumn = copiedItems.getColumn(0);
if (copiedQuantity.style?.font) copiedQuantity.style.font.bold = false;

const modelSource = workbook.addWorksheet('Loaded table');
modelSource.addRows([
  ['Item', 'Qty'],
  ['Pen', 5],
  ['Box', 3],
]);
const loadedSheet = {
  ...modelSource.model,
  tables: [
    {
      name: 'LoadedOrders',
      tableRef: 'A1:B3',
      headerRow: true,
      totalsRow: false,
      columns: [{ name: 'Item' }, { name: 'Qty' }],
    },
  ],
};
modelSource.model = loadedSheet;
const recovered = modelSource.getTable('LoadedOrders');
if (recovered) {
  recovered.addRow(['Cup', 7]);
  recovered.commit();
}

const labelTable = workbook.addWorksheet('Leading column').addTable({
  name: 'Labels',
  ref: 'A1',
  totalsRow: true,
  columns: [{ name: 'Item' }],
  rows: [['Pen']],
});
const itemField = labelTable.getColumn(0);
labelTable.addColumn({ name: 'Region' }, ['West'], 0);
labelTable.commit();
const movedLabel: string | undefined = itemField.totalsRowLabel;
void movedLabel;

const titles = workbook.addWorksheet('Titles');
const movedTable = titles.addTable({
  name: 'Sales',
  ref: 'A1',
  columns: [{ name: 'Team' }, styledQuantity],
  rows: [['A', 2]],
});
titles.insertRow(1, ['Report']);
titles.spliceColumns(1, 0, []);
const movedAddress: string = movedTable.ref;
void movedAddress;
titles.spliceRows(2, 2);
const removed: Excel.Table | undefined = titles.getTable('Sales');
void removed;
