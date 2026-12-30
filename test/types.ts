import ExcelTS, { Workbook, type Worksheet, type CellValue, type Row } from '@thegu/excelts';

const book: Workbook = new ExcelTS.Workbook();
const xlsxOwner: Workbook = book.xlsx.workbook;
const csvOwner: Workbook = book.csv.workbook;
const csvPlaceholder: null = book.csv.worksheet;
void [xlsxOwner, csvOwner, csvPlaceholder];
// @ts-expect-error Adapter owners are fixed for the lifetime of a workbook.
book.csv.workbook = book;
const sheet: Worksheet = book.addWorksheet('Users');
sheet.columns = [{ header: 'ID', key: 'id', width: 12 }];
const row: Row = sheet.addRow({ id: 1 });
const cellKinds: typeof ExcelTS.ValueType = row.getCell(1).constructor.Types!;
const hyperlinkType: string = book.xlsx.constructor.RelType!.Hyperlink;
const detachedAnchor: ExcelTS.Anchor = ExcelTS.Anchor.asInstance({ col: 1.5, row: 2.25 });
const existingAnchor: ExcelTS.Anchor = detachedAnchor.constructor.asInstance!(detachedAnchor);
const noAnchor: null = ExcelTS.Anchor.asInstance(null);
const absentAnchor: undefined = ExcelTS.Anchor.asInstance();
void [cellKinds, hyperlinkType, existingAnchor, noAnchor, absentAnchor];
// @ts-expect-error Relationship constants are shared and read-only.
book.xlsx.constructor.RelType!.Image = 'changed';
const value: CellValue = row.getCell('id').value;
const normalized: Exclude<CellValue, undefined> = sheet.getCell('Z1').value;
const existingRangeCell: ExcelTS.Cell | undefined = sheet.findCell('C3:D4');
void [normalized, existingRangeCell];
sheet.addRow([value, false, null] as const);
const clockTime = new Date('1899-12-30T12:00:00Z');
sheet.getCell('A4').value = clockTime;
sheet.getCell('B4').value = { formula: 'A4', result: clockTime };
sheet.getCell('B4').numFmt = 'hh:mm:ss';
const output: Promise<Uint8Array> = book.xlsx.writeBuffer();
void output;

// A numeric row alone always throws, even through an optional parameter.
const omittedColumn = (r: number): never => sheet.getCell(r);
const undefinedColumn = (r: number): never => sheet.getCell(r, undefined);
const forwardCell = (r: number | string, c?: number | string): ExcelTS.Cell => sheet.getCell(r, c);
const forwardNumeric = (r: number, c?: number | string): ExcelTS.Cell => sheet.getCell(r, c);
void [omittedColumn, undefinedColumn, forwardCell, forwardNumeric];
// @ts-expect-error A numeric row alone never returns a cell.
sheet.getCell(1).value = 'invalid';
// @ts-expect-error A row or address is required.
sheet.getCell();
// @ts-expect-error Invalid coordinate type.
sheet.getCell(false, 1);
// @ts-expect-error The optional column must be a string or a number.
sheet.getCell(1, null);
sheet.getCell('B1').value = { formula: 'SUM(A1:A3)', result: 10 };
sheet.getCell('D6').model = {
  address: 'D6',
  type: ExcelTS.ValueType.Hyperlink,
  style: {},
  text: undefined,
  value: undefined,
  hyperlink: '#A1',
};
// @ts-expect-error Direct link values require a label.
sheet.getCell('D6').value = { text: undefined, hyperlink: '#A1' };
const ordinaryLink: ExcelTS.CellHyperlinkValue = { text: 'Help', hyperlink: '#A1' };
const labelText: string = ordinaryLink.text;
const numericLink: ExcelTS.CellHyperlinkValue<number> = { text: 0, hyperlink: '#A1' };
const flagLink: ExcelTS.CellHyperlinkValue<boolean> = { text: false, hyperlink: '#A1' };
const dateLink: ExcelTS.CellHyperlinkValue<Date> = { text: new Date(), hyperlink: '#A1' };
const richLink: ExcelTS.CellHyperlinkValue<ExcelTS.CellRichTextValue> = {
  text: { richText: [{ text: 'Report' }] },
  hyperlink: '#A1',
};
const errorLink: ExcelTS.CellHyperlinkValue<ExcelTS.CellErrorValue> = {
  text: { error: '#DIV/0!' },
  hyperlink: '#A1',
};
sheet.addRow([numericLink, flagLink, dateLink, richLink, errorLink]);
// @ts-expect-error Nested links cannot be used as labels.
sheet.getCell('C6').value = { text: flagLink, hyperlink: '#A1' };
const linkedValue = sheet.getCell('C5').value;
if (linkedValue && typeof linkedValue === 'object' && 'hyperlink' in linkedValue) {
  const label = linkedValue.text;
  if (typeof label === 'object' && 'richText' in label) label.richText.push({ text: 'updated' });
  if (label instanceof Date) label.setUTCFullYear(2024);
  sheet.getCell('C6').value = { text: label, hyperlink: linkedValue.hyperlink };
}
const linkDisplay: string = sheet.getCell('C6').text;
void [labelText, linkDisplay];
// A formula accepts a link and a copy of a linked formula.
sheet.getCell('C6').value = { formula: '1+2', result: 3, hyperlink: '#A1', tooltip: 'Total' };
sheet.getCell('C6').value = { sharedFormula: 'C6', hyperlink: '#A1' };
sheet.getCell('C6').value = sheet.getCell('C5').value;
const linkedExpression: string | undefined = sheet.getCell('C6').formula;
void linkedExpression;
// @ts-expect-error Hyperlink labels do not accept arbitrary objects.
sheet.getCell('C6').value = { text: {}, hyperlink: '#A1' };
// @ts-expect-error The default label type remains string.
ordinaryLink.text = false;
sheet.getCell('B2').value = { text: 'Help', hyperlink: 'https://example.org/' };
sheet.getCell('A1').value = { formula: '1+1' };
// @ts-expect-error The lookup can miss.
const missing: Worksheet = book.getWorksheet('missing');
void missing;
// @ts-expect-error Only names or numeric IDs can select a worksheet for removal.
book.removeWorksheet(null);
// @ts-expect-error A boolean cannot select the first worksheet.
book.getWorksheet(false);

const column: import('@thegu/excelts').Column = sheet.getColumn('id');
const compressedColumns = column.constructor.toModel!(sheet.columns);
const expandedColumns: ExcelTS.Column[] | null = column.constructor.fromModel!(
  sheet,
  compressedColumns,
);
const inputRanges = [{ min: 1, max: 3, width: 16, style: { font: { bold: true } } }] as const;
column.constructor.fromModel!(sheet, inputRanges);
const rangeHidden: boolean | undefined = compressedColumns?.[0]?.hidden;
void [expandedColumns, rangeHidden];
// @ts-expect-error Both bounds are required for a range.
column.constructor.fromModel!(sheet, [{ min: 1 }]);
const iteration: ExcelTS.RowIterationOptions = { maxMergedCells: 25 };
sheet.eachRow(iteration, (r) => void r.cellCount);
column.eachCell(iteration, (c) => void c.address);
// @ts-expect-error Traversal limits are numeric.
sheet.eachRow({ maxMergedCells: '25' }, () => {});
column.width = 20;
const asAddress: ExcelTS.Address = row.getCell(1);
void asAddress;
const temporaryLabel: string | undefined = row.getCell(1).sheetName;
row.getCell(1).sheetName = undefined;
row.getCell(1).sheetName = temporaryLabel;
row.outlineLevel = undefined;
column.outlineLevel = undefined;
const ungrouped: number = row.outlineLevel;
void ungrouped;
row.values = { id: 3 };
sheet.getRows(1, 2)?.forEach((r) =>
  r.eachCell({ includeEmpty: true }, (cell, col) => {
    if (col === 1) cell.value = 4;
  }),
);
sheet.eachRow({ includeEmpty: true }, (r, n) => {
  if (n === 1) r.findCell(1);
});
const tabPosition: number = sheet.orderNo;
sheet.orderNo = tabPosition + 1;
// @ts-expect-error Tab order is numeric.
sheet.orderNo = '2';
book.eachSheet((tab, id) => {
  if (tab.name === 'Users') book.removeWorksheet(id);
});
// @ts-expect-error Widths are numeric.
column.width = '20';
book.properties.date1904 = true;
row.getCell(1).numFmt = 'yyyy-mm-dd';
row.values = [new Date()];
// @ts-expect-error Format codes must be text.
row.getCell(1).numFmt = 3;
const styled = sheet.getCell('A1');
styled.style = {
  font: { bold: true, color: { argb: 'FFFFFFFF' } },
  alignment: { horizontal: 'center' },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF004455' } },
};
styled.style.font = { name: 'Arial', size: 12 };
const detachedFormat: ExcelTS.CellModel = styled.model;
const importedFormatId: number | undefined = detachedFormat.style.numFmtId;
const importedRowFormatId: number | undefined = row.model?.style.numFmtId;
const sharedMergeRef: string | undefined = sheet.model.sharedMergeStyles?.[0]?.ref;
const sharedMergeFormat: string | undefined = sheet.model.sharedMergeStyles?.[0]?.style.numFmt;
void sharedMergeRef;
void sharedMergeFormat;
const importedColumnFormatId: number | undefined = sheet.model.cols?.[0]?.style?.numFmtId;
void [importedFormatId, importedRowFormatId, importedColumnFormatId];
detachedFormat.style.numFmtId = 44;
delete detachedFormat.style.numFmtId;
// @ts-expect-error Format IDs are numbers in detached models.
detachedFormat.style.numFmtId = '44';
// @ts-expect-error Format IDs are absent on live styles.
void styled.style.numFmtId;
styled.style.numFmt = '0.00';
styled.style.alignment = { horizontal: 'center' };
styled.style.fill = { type: 'pattern', pattern: 'solid' };
styled.style.border = { left: { style: 'thin' } };
styled.style.protection = { locked: false };
styled.style.font.bold = false;
const editedFont: ExcelTS.Font = { size: 12, color: { argb: 'FF112233' } };
editedFont.size = 20;
styled.font = editedFont;
styled.font!.color!.argb = 'FF223344';
// @ts-expect-error Font size remains numeric.
styled.font!.size = '20';
const nullResult: import('@thegu/excelts').FormulaResult = null;
sheet.getCell('C5').value = { formula: 'A1', result: nullResult };
sheet.getCell('C6').value = { sharedFormula: 'C5', result: null };
sheet.fillFormula('D5:D6', 'A1', [null, 0]);
sheet.fillFormula('E5:E6', 'A1', () => null, 'array');
// @ts-expect-error A formula result cannot contain another expression.
sheet.getCell('C1').value = { formula: '1', result: { formula: '2' } };
const readOptions: import('@thegu/excelts').XlsxReadOptions = {
  limits: { maxCells: 1000 },
  signal: new AbortController().signal,
};
const restored: Promise<Workbook> = book.xlsx.load(new Uint8Array(), readOptions);
function loadBrowserBytes(Bytes: Uint8ArrayConstructor, archive: ArrayBuffer) {
  const view = new Bytes(archive).subarray(2);
  void book.xlsx.load(view, readOptions);
  void book.xlsx.load(archive, readOptions);
  void book.addImage({ extension: 'gif', buffer: view });
  void book.addImage({ extension: 'gif', buffer: archive });
}
void loadBrowserBytes;
void restored;
const fromBase64: Promise<Workbook> = book.xlsx.load('UEs=', {
  base64: true,
  ignoreNodes: ['mergeCells'],
});
void fromBase64;
void book.xlsx.load(new Uint8Array(), { base64: true });
void book.xlsx.readFile('report.b64', { base64: true });
void new ModelContainer().xlsx.load('UEs=', { base64: true });
// @ts-expect-error The Base64 option must be boolean.
book.xlsx.load(new Uint8Array(), { base64: 'true' });
// @ts-expect-error Text requires explicit Base64 decoding.
book.xlsx.load('data', { base64: false });
// @ts-expect-error XLSX strings cannot be inferred as Base64.
book.xlsx.load('data');
const runs: import('@thegu/excelts').RichText[] = [
  { text: 'Hello', font: { bold: true } },
  { text: ' world' },
];
const rich: import('@thegu/excelts').CellRichTextValue = { richText: runs };
const emptyRichCell = sheet.getCell('H4');
emptyRichCell.value = { richText: [] };
if (
  emptyRichCell.value &&
  typeof emptyRichCell.value === 'object' &&
  'richText' in emptyRichCell.value
)
  emptyRichCell.value.richText.push({ text: 'Later' });
const error: import('@thegu/excelts').CellErrorValue = { error: ExcelTS.ErrorValue.Ref };
const standardCode: `${ExcelTS.ErrorValue}` = error.error;
const spill: CellValue = { error: '#SPILL!' };
const calculatedError: CellValue = { formula: 'NA()', result: { error: '#CALC!' } };
sheet.addRow([spill, calculatedError, { error: '#GETTING_DATA' }]);
void standardCode;
// @ts-expect-error The ExcelJS record type remains limited to the seven public enum members.
error.error = '#SPILL!';
// @ts-expect-error Unknown cached error codes are invalid.
sheet.getCell('Q3').value = { formula: 'NA()', result: { error: '#BAD!' } };
sheet.addRows([[rich, error, { formula: 'NA()', result: error }]]);
const dataType: import('@thegu/excelts').ValueType = sheet.getCell('A1').type;
void dataType;
sheet.findCell('A1')?.toCsvString();
sheet.dimensions.contains('A1');
const rowExtent: { min: number; max: number } | null = sheet.getRow(1).dimensions;
void rowExtent;
// @ts-expect-error ExcelJS types this as number but runtime returns bounds or null.
const numericRowExtent: number = sheet.getRow(1).dimensions;
void sheet.getSheetValues({ maxMergedCells: 250_000 });
// @ts-expect-error a field limit must be numeric
void sheet.getSheetValues({ maxMergedCells: 'large' });
void numericRowExtent;
// @ts-expect-error Invalid Excel error code.
sheet.getCell('B1').value = { error: '#NOT_REAL' };
const state: import('@thegu/excelts').WorksheetState = 'veryHidden';
const extra = book.addWorksheet('Extra', { state, autoFilter: 'A1:B3' });
book.addWorksheet('Legacy string', 'FF224466');
book.addWorksheet('Legacy color', { theme: 2, tint: 0.2 });
extra.name = undefined;
const defaultName: string = extra.name;
void defaultName;
// @ts-expect-error Only undefined restores the generated worksheet name.
extra.name = null;
// @ts-expect-error A worksheet ID cannot be used as a name.
extra.name = 42;
extra.name = 'Hidden';
const owner: Workbook = extra.getCell('A2').workbook;
const view: import('@thegu/excelts').WorkbookView = {
  x: 10,
  y: 20,
  width: 500,
  height: 400,
  activeTab: 0,
};
owner.views = [view];
owner.creator = 'Reporter';
owner.calcProperties.fullCalcOnLoad = false;
book.removeWorksheetEx(extra);
// @ts-expect-error invalid sheet state
extra.state = 'invisible';
const grid = book.addWorksheet('Grid', {
  properties: { outlineLevelRow: 2, defaultRowHeight: 18 },
});
grid.columns = [
  {
    key: 'person',
    header: ['Group', 'Name'],
    hidden: true,
    outlineLevel: 1,
    style: { font: { bold: true } },
  },
];
const first = grid.getColumn(1);
first.key = 'customer';
first.header = ['Org', 'Customer'];
first.values = [, 'A', 'B'];
first.eachCell((cell, i) => {
  if (i === 1) cell.numFmt = '@';
});
grid.getRow(3).hidden = true;
grid.getRow(3).outlineLevel = 2;
grid.getRow(3).font = { italic: true };
grid.getRow(3).style.font = { name: 'Arial' };
const mergedLayout = book.addWorksheet('Merged styles');
mergedLayout.getCell('B2').value = { formula: 'TODAY()', result: new Date() };
mergedLayout.mergeCells('B2:D4');
mergedLayout.getRow(3).font = { bold: true };
mergedLayout.getCell('B2').style = {};
mergedLayout.getColumn(2).numFmt = '0.00';
const mergeFollowerFormat: string | undefined = mergedLayout.getCell('C3').numFmt;
void mergeFollowerFormat;
const definitionStyle = { font: { bold: true, italic: false }, numFmt: '0.0' };
const amountColumn: ExcelTS.ColumnDefinition = { header: 'Amount', style: definitionStyle };
grid.getColumn(2).defn = amountColumn;
definitionStyle.font.italic = true;
const definedStyle: ExcelTS.CellStyle | undefined = grid.getColumn(2).defn.style;
void definedStyle;
for (const reset of [undefined, null, false, 0, ''] as const) first.defn = reset;
const afterReset: ExcelTS.ColumnDefinition = first.defn;
void afterReset;
// @ts-expect-error Truthy booleans are not column definitions.
first.defn = true;
// @ts-expect-error A style still needs a valid number format.
first.defn = { style: { numFmt: 1 } };
grid.getColumn(2).style.numFmt = '0.00';
grid.getColumn(2).style.alignment = { horizontal: 'center' };
grid.eachColumnKey((col, key) => {
  if (col && key === 'customer') col.width = 24;
});
const split: import('@thegu/excelts').WorksheetView = {
  state: 'split',
  tabSelected: true,
  xSplit: 1500,
  activePane: 'topRight',
};
split.topLeftCell = undefined;
grid.views = [split, { state: 'normal', showGridLines: false, zoomScale: 125 }];
grid.autoFilter = { from: 'A1', to: { row: 2, column: 4 } };
grid.headerFooter.oddHeader = '&CReport';
const headerPicture: import('@thegu/excelts').HeaderFooterPicture = {
  imageId: 0,
  width: 120,
  height: 40,
};
grid.headerFooter.pictures = { oddHeader: { left: headerPicture } };
// @ts-expect-error A section is left, center or right.
grid.headerFooter.pictures = { oddHeader: { middle: headerPicture } };
// @ts-expect-error Worksheet tabs use a boolean selection flag.
grid.views = [{ tabSelected: 1 }];
// @ts-expect-error Split panes use one of the four known positions.
grid.views = [{ state: 'split', activePane: 'middle' }];
const page: Partial<import('@thegu/excelts').PageSetup> = {
  paperSize: ExcelTS.PaperSize.A4,
  orientation: 'landscape',
  printArea: 'A1:G12',
  printTitlesColumn: 'A:B',
  fitToWidth: 1,
};
grid.pageSetup = page;
grid.pageSetup.paperSize = ExcelTS.PaperSize.A3;
grid.pageSetup.paperSize = 8;
grid.getRow(4).addPageBreak(1, 12);
const validation: import('@thegu/excelts').DataValidation = {
  type: 'list',
  formulae: ['"One,Two"'],
  allowBlank: true,
};
grid.getCell('A2').dataValidation = validation;
const timeRule: import('@thegu/excelts').DataValidation = {
  type: 'time',
  operator: 'greaterThan',
  formulae: ['TIME(10,0,0)'],
};
grid.getCell('D9').dataValidation = timeRule;
grid.dataValidations.add('D10', {
  type: 'time',
  operator: 'between',
  formulae: [0.25, 0.75] as const,
});
// @ts-expect-error Unknown validation types are rejected.
grid.getCell('D11').dataValidation = { type: 'clock', formulae: [0, 1] };
grid.dataValidations.add('B2:B100', validation);
const readonlyRule: import('@thegu/excelts').DataValidationInput = {
  type: 'whole',
  operator: 'between',
  formulae: [1, 5] as const,
};
grid.getCell('D1').dataValidation = readonlyRule;
const addedRule = grid.dataValidations.add('E1', readonlyRule);
if (addedRule.type !== 'any') addedRule.formulae[1] = 7;
grid.getCell('D2').dataValidation = { type: 'any', prompt: 'Enter a name' };
grid.getCell('D3').dataValidation = { showInputMessage: true, prompt: 'Prompt only' };
grid.getCell('D6').dataValidation = { type: 'any', formulae: [], prompt: 'Name' };
grid.dataValidations.add('D7', { formulae: [] as const, prompt: 'Address' });
// @ts-expect-error A prompt without a type cannot supply formula values.
grid.getCell('D8').dataValidation = { formulae: [1], prompt: 'Address' };
// @ts-expect-error Unrestricted validation has no formula.
grid.getCell('D4').dataValidation = { type: 'any', formulae: [1] };
// @ts-expect-error Whole-number validation still requires formulae.
grid.getCell('D5').dataValidation = { type: 'whole' };
// @ts-expect-error Numeric bounds cannot be boolean.
if (addedRule.type === 'whole') addedRule.formulae[0] = false;
// @ts-expect-error A date bound cannot be a boolean either.
grid.getCell('D12').dataValidation = { type: 'date', operator: 'equal', formulae: [true] };
grid.getCell('E2').dataValidation = { type: 'list', formulae: [false] as const };
grid.getCell('E3').dataValidation = { type: 'custom', formulae: [true] };
grid.getCell('B4').dataValidation = undefined;
const addresses = grid.dataValidations.model;
addresses.A1 = { type: 'any', prompt: 'Hint' };
addresses.C3 = undefined;
delete addresses.A1;
grid.dataValidations.model = { A1: readonlyRule, B2: undefined };
// @ts-expect-error A validation entry must be a rule or undefined.
addresses.C3 = true;
// @ts-expect-error unsupported validation operator
grid.getCell('B4').dataValidation = { type: 'whole', operator: 'gte', formulae: [5] };
const names: import('@thegu/excelts').DefinedNames = book.definedNames;
names.add('Grid!$C$2:$C$10', 'Values');
grid.getCell('A1').names = ['Label', 'Title'];
grid.getCell('A1').removeName('Title');
const nameModel: import('@thegu/excelts').DefinedNamesModel = names.model;
const rangeRecord: import('@thegu/excelts').DefinedNamesRanges = {
  name: 'Rate',
  ranges: ['Grid!$A$1'],
  hidden: true,
  comment: 'Tax & fee',
};
names.model = [...nameModel, rangeRecord];
const rangeComment: string | undefined = names.getRanges('Rate').comment;
void rangeComment;
// @ts-expect-error Visibility is a boolean.
rangeRecord.hidden = 1;
// @ts-expect-error A range comment must be text.
rangeRecord.comment = false;
const csv: import('@thegu/excelts').Csv = book.csv;
const csvOptions: import('@thegu/excelts').CsvReadOptions = {
  sheetName: 'Import',
  parserOptions: { delimiter: ';', trim: true, quote: false },
  map: (value, index) => (index ? Number(value) : value),
};
void csvOptions.map?.('001', 0);
const recordRead: import('@thegu/excelts').CsvReadOptions = {
  map(value, index, record) {
    if (record && !index) {
      record[1] = value;
      // @ts-expect-error raw input fields are strings
      record[1] = 42;
    }
    return value;
  },
};
void recordRead;
const csvSheet: Promise<Worksheet> = csv.read(
  (async function* () {
    yield 'ID;1';
  })(),
  csvOptions,
);
void book.csv.writeBuffer({ sheetName: '', sheetId: 2 });
void csvSheet;
void book.csv.writeBuffer({
  sheetName: 'Grid',
  maxMergedCells: 250_000,
  map(value, index, record) {
    if (record && !index) record[1] = { formula: '1+2', result: 3 };
    return value;
  },
  maxMergedBytes: 16 * 1024 * 1024,
  formatterOptions: { quoteColumns: [true, false], writeBOM: true, writeHeaders: false },
  escapeFormulas: true,
});

const rectangle: import('@thegu/excelts').Location = { top: 2, left: 2, bottom: 3, right: 3 };
sheet.fillFormula(rectangle, 'A1*2', (r, c) => r + c);
const sortKeys: import('@thegu/excelts').RowSortKey[] = [{ column: 2, descending: true }, 'C', 4];
const sortOptions: import('@thegu/excelts').RowSortOptions = { caseSensitive: true };
sheet.sortRows('A2:D9', 'B');
sheet.sortRows('A2:D9', sortKeys, sortOptions);
new stream.xlsx.WorkbookWriter().addWorksheet('Sorted').sortRows('A2:D9', sortKeys);
// @ts-expect-error A sort key needs a column.
sheet.sortRows('A2:D9', { descending: true });
sheet.fillFormula(
  'D1:E2',
  'A1:B2',
  [
    [1, 2],
    [3, 4],
  ],
  'array',
);
const follower: import('@thegu/excelts').CellSharedFormulaValue = {
  sharedFormula: 'B2',
  result: false,
};
sheet.getCell('B3').value = follower;
const inferredMaster: import('@thegu/excelts').CellModel = {
  address: 'C3',
  type: ExcelTS.ValueType.Formula,
  style: {},
  formula: 'A3+1',
  result: 0,
  shareType: 'shared',
  si: 0,
  range: { model: { top: 3, left: 3, bottom: 4, right: 5 } },
};
sheet.getCell('C3').model = inferredMaster;
// @ts-expect-error Bounds on a manual formula group must be local.
inferredMaster.range = { model: { top: 3, left: 3, bottom: 4, right: 5, sheetName: 'Other' } };
sheet.mergeCells('B2', 'C3', 'Users');
sheet.unMergeCells(rectangle);
sheet.mergeCellsWithoutStyle([2, 2, 3, 3] as const);
sheet.unMergeCells(['B2', 'C3', 'Users']);

const address: import('@thegu/excelts').Address = {
  row: '1',
  col: '1',
  address: 'A1',
  $col$row: '$A$1',
};
row.getCellEx(address);
row.splice(1, 0, 'text', false);
declare const importedCells: readonly unknown[];
declare const importedLines: readonly (readonly unknown[])[];
row.splice(2, 1, ...importedCells);
sheet.spliceRows(2, 1, ...importedLines);
sheet.spliceColumns(2, 1, ...importedLines);
row.splice(2, 1, { expected: true });
// @ts-expect-error A record with a recognized key must have that value shape.
row.splice(2, 1, { formula: 5 });
sheet.getCell('A1').value = { id: 1, tags: ['a'], nested: { at: new Date() } };
// @ts-expect-error Known invalid row elements still fail.
sheet.spliceRows(2, 1, [new Map()]);
// @ts-expect-error Known invalid column elements still fail.
sheet.spliceColumns(2, 1, [false, 5n]);
interface ItemRecord {
  readonly sku: string;
  qty?: number;
  when: Date;
}
interface InvalidRecord {
  readonly sku: string;
  qty?: bigint;
}
declare const itemRecord: ItemRecord;
declare const invalidRecord: InvalidRecord;
declare const dynamicRecord: Readonly<Record<string, unknown>>;
declare const mixedRecords: readonly (ItemRecord | readonly CellValue[])[];
sheet.addRow(itemRecord);
sheet.insertRow(1, dynamicRecord);
book.adjustReferences = true;
const adjusts: boolean = book.adjustReferences;
void adjusts;
// @ts-expect-error The setting is a boolean.
book.adjustReferences = 'yes';
sheet.addRows(mixedRecords);
sheet.insertRows(2, [itemRecord, dynamicRecord, importedCells] as const);
// @ts-expect-error A named interface with a known invalid value must fail.
sheet.addRow(invalidRecord);
// @ts-expect-error A typed index signature cannot supply bigint values.
sheet.insertRow(1, {} as Record<string, bigint>);
// @ts-expect-error A batch with known invalid fields cannot be appended.
sheet.addRows([itemRecord, invalidRecord] as const);
// @ts-expect-error Mixing a dynamic array with a typed invalid record still fails.
sheet.insertRows(1, [importedCells, invalidRecord] as const);
declare const invalidIndexed: { [key: string]: unknown; qty: bigint };
// @ts-expect-error A dynamic index signature cannot hide an invalid known field.
sheet.addRow(invalidIndexed);
// @ts-expect-error Methods are not cell values.
sheet.addRow(new Map<string, number>());
// @ts-expect-error A single scalar is not a keyed record.
sheet.addRow(10);
const badCells = [42n];
const badLines = [badCells];
// @ts-expect-error Even in a spread, a known bigint is not a cell.
row.splice(2, 1, ...badCells);
// @ts-expect-error A known array of bigint arrays is not a valid row block.
sheet.spliceRows(2, 1, ...badLines);
// @ts-expect-error A known array of bigint arrays is not a valid column block.
sheet.spliceColumns(2, 1, ...badLines);
// @ts-expect-error A block requires an array per column.
sheet.spliceColumns(2, 1, ...importedCells);
sheet.addRow(importedCells);
sheet.insertRow(1, importedCells, 'i');
sheet.addRows(importedLines);
sheet.insertRows(2, importedLines);
sheet.addRows(importedCells);
sheet.insertRows(2, importedCells, 'o');
// @ts-expect-error A known invalid value cannot bypass the typed append.
sheet.addRow(badCells);
// @ts-expect-error A concrete invalid tuple is still checked.
sheet.insertRow(1, ['input', new Map()]);
// @ts-expect-error Known invalid nested arrays cannot be appended.
sheet.addRows(badLines);
// @ts-expect-error A typed scalar array is not a row batch.
sheet.insertRows(2, [1, 2]);
// @ts-expect-error Keyed row values must be cells.
sheet.addRows([{ id: 1n }]);
sheet.insertRow(1, { id: 5 }, 'o+');
sheet.insertRows(2, [[3], [4]], 'i+');
sheet.duplicateRow(3, 1, true);
sheet.duplicateRow(3);
sheet.duplicateRow(3, undefined, true);
// @ts-expect-error Only an omitted or undefined count defaults to one.
sheet.duplicateRow(3, null);
sheet.spliceRows(1, 2, [9]);
sheet.spliceColumns(2, 0, ['column', 1, 2]);
sheet.addRows([[1], [2]], 'i');

const borders: import('@thegu/excelts').Borders = {
  diagonal: { up: true, style: 'thin', color: { theme: 1 } },
};
const stops: import('@thegu/excelts').GradientStop[] = [
  { position: 0, color: { theme: 2 } },
  { position: 1, color: { argb: 'FF112233' } },
];
const pathFill: import('@thegu/excelts').FillGradientPath = {
  type: 'gradient',
  gradient: 'path',
  center: { left: 0.2, top: 0.15, right: 0, bottom: 0.75 },
  stops,
};
sheet.getCell('A4').fill = pathFill;
const immutableStops: readonly import('@thegu/excelts').GradientStop[] = stops;
const gradientInput = { ...pathFill, stops: immutableStops };
sheet.getCell('A4').fill = gradientInput;
sheet.getRow(4).style = { fill: gradientInput };
sheet.getColumn(4).fill = gradientInput;
const inputColumns: import('@thegu/excelts').TableProperties['columns'] = [
  { name: 'Units', style: { fill: gradientInput } },
];
const decoratedTable = sheet.addTable({
  name: 'Decorated',
  ref: 'H20',
  columns: inputColumns,
  rows: [[1]],
});
const calculatedColumn = decoratedTable.getColumn(0);
calculatedColumn.calculatedColumnFormula = '1+1';
calculatedColumn.calculatedColumnFormulaIsArray = false;
calculatedColumn.filters = { blank: false, values: ['R&D'] };
calculatedColumn.filters.values.push('Sales');
calculatedColumn.filters.calendarType = 'gregorian';
calculatedColumn.filters.dateGroups = [{ year: 2024, month: 2, dateTimeGrouping: 'month' }];
// @ts-expect-error Weeks are not a date group unit.
calculatedColumn.filters.dateGroups.push({ year: 2024, dateTimeGrouping: 'week' });
// @ts-expect-error Calendar names are fixed by the XLSX format.
calculatedColumn.filters.calendarType = 'unknown';
// @ts-expect-error The filter blank flag must be boolean.
calculatedColumn.filters.blank = 1;
const worksheetCriteria = sheet.model.autoFilterCriteria;
if (worksheetCriteria) {
  worksheetCriteria.sortState = {
    ref: 'A1:B4',
    caseSensitive: true,
    conditions: [
      { ref: 'B2:B4', descending: true },
      { ref: 'A2:A4', customList: 'Pen,Ink,Pad' },
    ],
  };
  // @ts-expect-error Only value-based sort keys are supported.
  worksheetCriteria.sortState.conditions.push({ ref: 'B2:B4', sortBy: 'icon' });
}
const comparisonColumn: import('@thegu/excelts').TableColumnProperties = {
  name: 'Label',
  customFilters: { rules: [{ value: 'P*' }, { operator: 'notEqual', value: 'Pen' }] },
};
// @ts-expect-error Operators use the OOXML literal names.
comparisonColumn.customFilters?.rules.push({ operator: '!=', value: 'Paper' });
const columnFormula: string | undefined = calculatedColumn.column.calculatedColumnFormula;
void columnFormula;
// @ts-expect-error array metadata must be boolean
calculatedColumn.calculatedColumnFormulaIsArray = 1;
const tableFill = decoratedTable.getColumn(0).style?.fill;
if (tableFill?.type === 'gradient')
  tableFill.stops.splice(1, 0, { position: 0.5, color: { theme: 3 } });
const presentation: import('@thegu/excelts').Style = {
  border: borders,
  fill: { type: 'gradient', gradient: 'angle', degree: 90, stops },
  protection: { locked: false },
  alignment: { textRotation: 'vertical', readingOrder: 'rtl' },
  font: { strike: true, shadow: true, condense: false, underline: 'doubleAccounting' },
};
sheet.getCell('A1').style = presentation;
sheet.getColumn('A').border = borders;
row.protection = { hidden: true };
const conditional: import('@thegu/excelts').ConditionalFormattingOptions = {
  ref: 'A1:A10',
  rules: [
    { type: 'expression', formulae: ['A1>1'], style: { font: { bold: true } } },
    { type: 'timePeriod', timePeriod: 'lastMonth' },
    { type: 'cellIs', operator: 'between', formulae: [1, 5] },
  ],
};
sheet.addConditionalFormatting(conditional);
sheet.removeConditionalFormatting((group) => group.ref === 'A1');
sheet.removeConditionalFormatting((group, index, groups) => {
  const list: ExcelTS.ConditionalFormattingOptions[] = groups;
  return list[index] === group && group.rules.length;
});
sheet.removeConditionalFormatting(null);
// @ts-expect-error A string is not a group selector.
sheet.removeConditionalFormatting('A1');
// @ts-expect-error The group list is an array of formatting groups.
sheet.removeConditionalFormatting((_group, _index, groups: string[]) => groups.length);
const thresholds: import('@thegu/excelts').Cvfo[] = [{ type: 'min' }, { type: 'max' }];
sheet.addConditionalFormatting({
  ref: 'A1:A4',
  rules: [
    { type: 'colorScale', cfvo: thresholds, color: [{ theme: 3 }, { theme: 4 }] },
    { type: 'iconSet', iconSet: '3TrafficLights' },
    // @ts-expect-error The README default is a rule alias, not a custom icon identifier.
    { type: 'iconSet', icons: [{ iconSet: '3TrafficLights' }] },
    {
      type: 'iconSet',
      iconSet: '3Triangles',
      custom: true,
      icons: [{ iconSet: '3Arrows', iconId: 2 }, { iconSet: 'NoIcons' }, { iconSet: '5Boxes' }],
    },
    {
      type: 'dataBar',
      cfvo: thresholds,
      axisPosition: 'middle',
      gradient: false,
      border: true,
      borderColor: { theme: 3 },
      negativeBarColorSameAsPositive: false,
      negativeBarBorderColorSameAsPositive: false,
      negativeFillColor: { argb: 'FF990000' },
      negativeBorderColor: { indexed: 4 },
      axisColor: { theme: 2, tint: 0.25 },
    },
  ],
});

const permissions: Partial<import('@thegu/excelts').WorksheetProtection> = {
  spinCount: 100000,
  sort: true,
};
const protectedSheet: Promise<void> = sheet.protect('example', permissions);
void protectedSheet;
// The ExcelJS declaration requires both arguments. Its runtime does not.
const withoutPassword: Promise<void>[] = [sheet.protect(), sheet.protect(undefined, permissions)];
void withoutPassword;
sheet.unprotect();
const orders: import('@thegu/excelts').Table = sheet.addTable({
  name: 'Orders',
  ref: 'G1',
  totalsRow: true,
  columns: [{ name: 'ID' }, { name: 'Quantity', totalsRowFunction: 'sum' }],
  rows: [[1, 2]],
});
orders.addRow([2, 5]);
orders.addRow(importedCells);
orders.addColumn({ name: 'Values' }, importedCells, 1);
const rawOptions: ExcelTS.TableProperties = {
  name: 'Raw',
  ref: 'A1',
  columns: [{ name: 'Values' }],
  rows: importedLines,
};
sheet.addTable(rawOptions);
sheet.addTable({ ...rawOptions, rows: importedLines });
const typedOptions: ExcelTS.TableProperties<ExcelTS.CellValue> = { ...rawOptions, rows: [[1]] };
const typedValue: ExcelTS.CellValue = sheet.addTable(typedOptions).rows[0]?.[0];
const capturedValue: ExcelTS.CellValue = sheet.model.tables[0]?.rows[0]?.[0];
void [typedValue, capturedValue];
// @ts-expect-error Table row elements cannot be known bigints.
orders.addRow(badCells);
// @ts-expect-error Table column elements must be valid cell values.
orders.addColumn({ name: 'Bad' }, [new Map()], 1);
// @ts-expect-error Known invalid cells are rejected in direct table options.
sheet.addTable({ ...rawOptions, rows: badLines });
// @ts-expect-error Concrete invalid table literals are still checked.
sheet.addTable({ name: 'Bad', ref: 'A1', columns: [{ name: 'Bad' }], rows: [[1n]] });
const invalidOptions: ExcelTS.TableProperties<ExcelTS.CellValue> = {
  ...typedOptions,
  // @ts-expect-error Explicitly typed options retain cell validation.
  rows: badLines,
};
void invalidOptions;
// @ts-expect-error A table needs an array for each row.
sheet.addTable({ ...rawOptions, rows: importedCells });
const orderColumn: ExcelTS.TableColumn = orders.getColumn(1);
const registeredOrder: ExcelTS.Table | undefined = sheet.tables.Orders;
const orderModel: ExcelTS.TableModel = orders.table;
const field: ExcelTS.TableColumnProperties = orderColumn.column;
const ownerTable: ExcelTS.Table = orderColumn.table;
const originalIndex: number = orderColumn.index;
void [registeredOrder, orderModel, field, ownerTable, originalIndex];
orderColumn.filterButton = true;
// @ts-expect-error Registry changes go through addTable or removeTable.
sheet.tables.Orders = orders;
// @ts-expect-error A handle keeps its original index.
orderColumn.index = 2;
orders.addColumn({ name: 'Tax' }, [3, 4], 1);
orders.removeColumns(1, 1);
orders.commit();
sheet.getTable('Orders')?.removeRows(0, 1);
sheet.removeTable('Orders');
const comment: import('@thegu/excelts').Comment = {
  texts: [{ text: 'Check', font: { bold: true } }],
  editAs: 'oneCells',
  margins: { insetmode: 'custom', inset: [0.1, 0.2, 0.3, 0.4] },
  protection: { locked: 'True', lockText: 'False' },
};
comment.anchor = '1, 34, 2, 9, 4, 51, 8, 4';
const noteAnchor: string | undefined = comment.anchor;
void noteAnchor;
// @ts-expect-error A note anchor uses the comma-separated VML form.
comment.anchor = { left: 1, right: 4, top: 2, bottom: 8 };
sheet.getCell('A1').note = comment;
comment.texts!.push({ text: ' appended' });
comment.margins!.inset![1] = 0.4;
const readonlyNote = {
  texts: [{ text: 'Static' }],
  margins: { inset: [0.1, 0.2, 0.3, 0.4] },
} as const;
sheet.getCell('C1').note = readonlyNote;
sheet.getCell('B1').note = 'Plain note';
sheet.getCell('D1').note = { texts: [] as const, editAs: 'twoCells' };
sheet.getCell('E1').note = {};
// @ts-expect-error Empty note objects accept an omitted list or an array of runs.
sheet.getCell('F1').note = { texts: '' };
const pixel: import('@thegu/excelts').Image = { extension: 'png', buffer: new Uint8Array([1, 2]) };
const pictureId = book.addImage(pixel);
const mediaEntry: Readonly<import('@thegu/excelts').WorkbookImage> | undefined =
  book.media[pictureId];
const imageIndex: number | undefined = book.getImage(pictureId)?.index;
const imageName: string | undefined = mediaEntry?.name;
void [imageName, imageIndex];
book.media[pictureId]!.buffer = new Uint8Array([1, 2, 3]);
book.getImage(pictureId)!.extension = 'png';
sheet.addImage(pictureId, 'B2:C3');
sheet.addImage(pictureId, {
  tl: { col: 0.5, row: 1 },
  ext: { width: 200, height: 100 },
  hyperlinks: { hyperlink: 'https://example.org' },
});
const placedPicture = sheet.getImages()[1]!;
const pictureSheet: ExcelTS.Worksheet = placedPicture.worksheet;
const pictureModel: ExcelTS.ImagePlacementModel = placedPicture.model;
const scale: number = placedPicture.range.tl.colWidth + placedPicture.range.tl.rowHeight;
placedPicture.model = { type: 'image', imageId: pictureId, range: 'C3:D4' };
placedPicture.model = pictureModel;
// @ts-expect-error Use addBackgroundImage to set a worksheet background.
placedPicture.model = { type: 'background', imageId: pictureId };
void [pictureSheet, scale];
const editablePicture = sheet.getImages()[1]!.range;
editablePicture.ext!.width = 210;
editablePicture.ext!.height = 110;
editablePicture.hyperlinks!.hyperlink = 'https://example.org/report';
editablePicture.hyperlinks!.tooltip = 'Report';
sheet.addBackgroundImage(pictureId);
const backgroundId: number | undefined = sheet.getBackgroundImageId();
if (backgroundId !== undefined) void book.getImage(backgroundId);
detachedAnchor.worksheet = sheet;
detachedAnchor.worksheet = undefined;
// @ts-expect-error The anchor needs a worksheet for scaling.
detachedAnchor.worksheet = {};
const origin: import('@thegu/excelts').IAnchor | undefined = sheet.getImages()[0]?.range.tl;
void origin;

const zipSettings: import('@thegu/excelts').JSZipGeneratorOptions = {
  compression: 'DEFLATE',
  compressionOptions: { level: 2 },
};
const writeOptions: import('@thegu/excelts').XlsxWriteOptions = {
  zip: zipSettings,
  maxImplicitStyleCells: 500_000,
  useSharedStrings: false,
  useStyles: false,
};
void book.xlsx.writeBuffer(writeOptions);
// @ts-expect-error The generated style budget is a count.
void book.xlsx.writeBuffer({ maxImplicitStyleCells: '500' });
// @ts-expect-error Unsupported ZIP compression method.
void book.xlsx.writeFile('out.xlsx', { zip: { compression: 'BZIP2' } });
const selective: import('@thegu/excelts').XlsxReadOptions = {
  ignoreNodes: ['dataValidations', 'sheetViews'],
};
void book.xlsx.load(new Uint8Array(), selective);
// @ts-expect-error ignoreNodes requires a list.
void book.xlsx.readFile('in.xlsx', { ignoreNodes: 'drawing' });

import type {
  HeaderArray,
  HeaderTransformFunction,
  QuoteColumnMap,
  QuoteColumns,
  RowArray,
  RowHashArray,
  RowMap,
  Rows,
  RowTransformCallback,
  RowTransformFunction,
} from '@thegu/excelts';
const headers: HeaderArray = ['id', null, 'value'];
const rename: HeaderTransformFunction = (names) => names.map((name) => name?.toLowerCase());
void book.csv.readFile('a.csv', { parserOptions: { headers } });
void book.csv.readFile('b.csv', { parserOptions: { headers: rename } });
const force: QuoteColumnMap = { value: true };
const quoted: QuoteColumns = force;
const pairs: RowHashArray = [
  ['id', 1],
  ['value', 'a'],
];
const fields: RowArray = ['1', 'a'];
const named: RowMap = { id: 1, value: 'a' };
const variants: Rows[] = [pairs, fields, named];
const transform: RowTransformFunction = (input, done: RowTransformCallback) =>
  done(null, variants[input.length]);
void book.csv.writeBuffer({ formatterOptions: { quoteColumns: quoted, transform, headers: true } });
void book.csv.writeBuffer({ formatterOptions: { transform: (row) => ({ id: row[0] }) } });
const extent: import('@thegu/excelts').Range = sheet.dimensions;
extent.model = { top: 1, left: 2, bottom: 3, right: 4 };
extent.model.sheetName = 'Data';
extent.model.right = 5;
const rightEdge: number = extent.model.right;
void rightEdge;
extent.decode("'July Data'!B2:C4");
extent.decode([1, 2, 3, 4, 'Sales']);
extent.decode('A1', 'C4', 'Sales');
extent.expandRow(row);
extent.expandToAddress('E8');
extent.expand(1, 1, 2, 2);
extent.sheetName = 'New';
extent.decode(extent);
// @ts-expect-error A single numeric coordinate is incomplete.
extent.decode(1);
const matrix: import('@thegu/excelts').CellMatrix = book.definedNames.getMatrix('Items');
matrix.template = { review: { tags: ['input'] }, priority: 1 };
const templateField: unknown = matrix.getCell('Users!B1').review;
void templateField;
matrix.template = undefined;
// @ts-expect-error A matrix template is a metadata record.
matrix.template = 'text';
const namedMatrix: ExcelTS.CellMatrix | undefined = book.definedNames.matrixMap.Items;
const namedMember: ExcelTS.MatrixAddress | undefined = namedMatrix?.sheets.Users?.[1]?.[2];
void namedMember;
// @ts-expect-error Matrix registrations belong to DefinedNames.
book.definedNames.matrixMap.Items = matrix;
// @ts-expect-error Edit cells through the sparse grid instead of replacing its registration.
matrix.sheets.Users = [];
const targetCell = matrix.getCellAt('Users', 1, 2);
matrix.removeCellEx(targetCell);
matrix.findCellEx({ sheetName: 'Users', row: 1, col: 3 }, true);
matrix.map((addr) => addr.$col$row);
const point = { sheetName: 'Users', row: 2, col: 3 };
const matrixSheet = matrix.findSheet(point, false);
const matrixRow = matrix.findSheetRow(matrixSheet, point, false);
const appendedRows: number | undefined = matrixSheet?.push(undefined, matrixRow, []);
const appendedPoints: number | undefined = matrixRow?.push(undefined, targetCell);
void [appendedRows, appendedPoints];
const movedRows: number | undefined = matrixSheet?.unshift(undefined, []);
const movedPoints: number | undefined = matrixRow?.unshift(undefined);
const firstRow: (ExcelTS.MatrixAddress | undefined)[] | undefined = matrixSheet?.shift();
const firstPoint: ExcelTS.MatrixAddress | undefined = matrixRow?.shift();
void [movedRows, movedPoints, firstRow, firstPoint];
const reversedGrid: typeof matrixSheet = matrixSheet?.reverse();
const reversedRow: typeof matrixRow = matrixRow?.reverse();
void [reversedGrid, reversedRow];
const copiedGrid: typeof matrixSheet = matrixSheet?.copyWithin(-1, 0, 1);
const copiedRow: typeof matrixRow = matrixRow?.copyWithin(0, 0);
void [copiedGrid, copiedRow];
const clearedGrid: typeof matrixSheet = matrixSheet?.fill(undefined, 1, -1);
const clearedRow: typeof matrixRow = matrixRow?.fill(undefined);
void [clearedGrid, clearedRow];
// @ts-expect-error A named row accepts matching addresses or undefined.
matrixRow?.fill(1);
// @ts-expect-error A named grid appends rows, not individual points.
matrixSheet?.push(targetCell);
const removedPoint: ExcelTS.MatrixAddress | undefined = matrixRow?.pop();
const removedNamedRow: (ExcelTS.MatrixAddress | undefined)[] | undefined = matrixSheet?.pop();
const replacedNamedRow: (ExcelTS.MatrixAddress | undefined)[] | undefined = matrixSheet?.splice(
  1,
  1,
  matrixRow,
)[0];
const shiftedRows = matrixSheet?.splice(2, 0, []);
const shiftedEntry: ExcelTS.MatrixAddress | undefined = shiftedRows?.[0]?.[1];
void [replacedNamedRow, shiftedEntry];
const removedNamedRows: ((ExcelTS.MatrixAddress | undefined)[] | undefined)[] | undefined =
  matrixSheet?.splice(-3);
const removedPoints: (ExcelTS.MatrixAddress | undefined)[] | undefined = matrixRow?.splice(1, 10);
const shiftedPoints: (ExcelTS.MatrixAddress | undefined)[] | undefined = matrixRow?.splice(
  2,
  0,
  removedPoint,
);
void [removedPoint, removedNamedRow, removedNamedRows, removedPoints, shiftedPoints];
const scratchRows: ExcelTS.Address[][] = [];
const scratchAddress: ExcelTS.Address = { row: '2', col: '3', address: 'C2', $col$row: '$C$2' };
const qualifiedPoint = { ...scratchAddress, sheetName: 'Users' };
matrix.findSheet({ sheetName: 'Users' }, true);
matrix.findSheet({ sheetName: 'Users', top: 1, left: 1, bottom: 3, right: 3 });
matrix.findSheet(qualifiedPoint);
matrix.addCellEx(qualifiedPoint);
const decimalResult: number = matrix.getCellEx(qualifiedPoint).row;
matrix.findCellEx(qualifiedPoint, true);
matrix.removeCellEx(qualifiedPoint);
book.definedNames.addEx(qualifiedPoint, 'Items');
book.definedNames.getNamesEx(qualifiedPoint);
book.definedNames.removeEx(qualifiedPoint, 'Items');
book.definedNames.removeAllNames(qualifiedPoint);
void decimalResult;
// @ts-expect-error A plain address does not guarantee a sheet.
matrix.findSheet(scratchAddress);
const namedBounds = { sheetName: 'Users', top: 1, left: 1, bottom: 3, right: 3 };
const forwardedBounds: ExcelTS.Location = namedBounds;
matrix.findSheet(forwardedBounds);
matrix.addCellEx(forwardedBounds);
// @ts-expect-error A rectangle must include all four bounds.
matrix.findSheet({ top: 1, left: 1, bottom: 3 });
// @ts-expect-error A sheet qualifier must be a string.
matrix.addCellEx({ ...namedBounds, sheetName: 3 });
// @ts-expect-error A point lookup requires both coordinates.
matrix.findCellEx({ sheetName: 'Users' });
const scratchRow = matrix.findSheetRow(scratchRows, { row: '2' }, true);
const scratchPoint: ExcelTS.Address | undefined = matrix.findRowCell(
  scratchRow,
  scratchAddress,
  true,
);
const livePoint: ExcelTS.MatrixAddress | undefined = matrix.findSheetRow(
  matrixSheet,
  scratchAddress,
)?.[3];
void [scratchPoint, livePoint];
declare const importedSlots: unknown[];
declare const createSlot: boolean;
const importedSlot = matrix.findRowCell(importedSlots, scratchAddress, createSlot);
// @ts-expect-error The caller may have supplied a non-address value.
const assumedAddress: ExcelTS.Address | undefined = importedSlot;
const textSlots: string[] = [];
const textSlot: string | undefined = matrix.findRowCell(textSlots, scratchAddress, false);
// @ts-expect-error Creation would put an address into a string array.
matrix.findRowCell(textSlots, scratchAddress, true);
// @ts-expect-error A dynamic flag could enable creation.
matrix.findRowCell(textSlots, scratchAddress, createSlot);
const mixedSlots: (string | ExcelTS.Address)[] = [];
const mixedSlot: string | ExcelTS.Address | undefined = matrix.findRowCell(
  mixedSlots,
  scratchAddress,
  true,
);
declare const reflected: ReturnType<ExcelTS.CellMatrix['findRowCell']>;
const reflectedSlot: ExcelTS.Address | undefined = reflected;
void [assumedAddress, textSlot, mixedSlot, reflectedSlot];
// @ts-expect-error A row lookup needs a row number or its decimal representation.
matrix.findSheetRow(scratchRows, { row: false }, true);
// @ts-expect-error A column alone does not select a row.
matrix.findSheetRow(scratchRows, { col: 2 }, false);
const matrixLabel: string | undefined = matrix.findRowCell(matrixRow, point, false)?.address;
void matrixLabel;
if (matrixRow) {
  matrixRow[3] = { ...point, address: 'C2', $col$row: '$C$2' };
  delete matrixRow[3];
  matrixRow.length = 3;
}
book.definedNames.getRanges('Alias', matrix);

const cellState: import('@thegu/excelts').CellModel = row.getCell(1).model;
if (cellState.style.font) cellState.style.font.bold = true;
row.getCell(1).model = cellState;
const declaredModel: ExcelTS.CellModelInput = {
  address: { address: 'B2', $col$row: '$B$2', row: '2', col: '2' },
  style: {},
  type: ExcelTS.ValueType.Number,
  value: 23,
  comment: { texts: [{ text: 'Declared' }], margins: { inset: [new Number(0.1), 0.2, 0.3, 0.4] } },
};
const declaredRow: ExcelTS.RowModelInput = { number: 2, cells: [declaredModel] };
row.model = declaredRow;
row.getCell(2).model = declaredModel;
const emittedAddress: string = row.getCell(2).model.address;
const emittedComment: 'note' | undefined = row.getCell(2).model.comment?.type;
void [emittedAddress, emittedComment];
// @ts-expect-error The raw input cannot be mistaken for a normalized snapshot.
const wrongSnapshot: ExcelTS.CellModel = declaredModel;
void wrongSnapshot;
// @ts-expect-error Address records include both A1 spellings and both coordinates.
row.getCell(2).model = { ...declaredModel, address: { row: 2, col: 2 } };
const rowState: import('@thegu/excelts').RowModel | null = row.model;
row.model = rowState;
row.model = { height: 18, hidden: false };
const sparseModel = [
  { ...cellState, address: 'A3' },
  { type: ExcelTS.ValueType.Number, value: 42, style: {} },
  { ...cellState, address: null },
] as const;
row.model = { number: 3, cells: sparseModel };
// @ts-expect-error Only row assignment can infer a missing address.
row.getCell(1).model = sparseModel[1];
// @ts-expect-error An explicit row model address must be a string or null.
row.model = { cells: [{ ...cellState, address: 3 }] };
// @ts-expect-error Cell models use A1 address strings.
row.getCell(1).model = { ...cellState, address: 1 };
const unmarkedLink: import('@thegu/excelts').CellModel = {
  address: 'B2',
  type: ExcelTS.ValueType.Merge,
  style: {},
  master: 'C3',
};
const linkStyle: 'shared' | 'independent' | undefined = unmarkedLink.directMerge;
void linkStyle;
const workbookSnapshot: import('@thegu/excelts').WorkbookModel = book.model;
const worksheetSnapshot: import('@thegu/excelts').WorksheetModel = sheet.model;
const loadedSheet = {
  ...worksheetSnapshot,
  rowBreaks: [{ id: 4, max: 16838, man: 1 }],
  tables: [
    {
      name: 'Orders',
      tableRef: 'A1:B3',
      headerRow: true,
      totalsRow: false,
      columns: [{ name: 'Item' }, { name: 'Qty' }],
    },
  ],
};
sheet.model = loadedSheet;
const writtenSheet: import('@thegu/excelts').WorksheetModelInput = {
  ...loadedSheet,
  pageSetup: { orientation: 'landscape', margins: null },
  tables: [
    {
      ...loadedSheet.tables[0]!,
      columns: [{ name: 'Item' }, { name: 'Qty', style: { numFmt: '0.00', numFmtId: 2 } }],
    },
  ],
  conditionalFormattings: [
    {
      ref: 'B2:B3',
      rules: [
        { type: 'expression', formulae: ['B2>0'], style: { numFmt: '0.0000', numFmtId: 164 } },
      ],
    },
  ],
};
sheet.model = writtenSheet;
const { id: incomingId, name: incomingName, state: incomingState, ...sheetBody } = writtenSheet;
const assignment: ExcelTS.WorksheetModelAssignment = sheetBody;
sheet.model = assignment;
sheet.model = { ...sheetBody, name: incomingName, state: undefined, id: undefined };
sheet.model = { ...sheetBody, state: incomingState, id: incomingId };
// @ts-expect-error Restoring a whole workbook requires complete worksheet identities.
book.model = { worksheets: [sheetBody] };
// @ts-expect-error Direct assignment validates any supplied state.
sheet.model = { ...sheetBody, state: 'deleted' };
// @ts-expect-error A supplied ID must be numeric.
sheet.model = { ...sheetBody, id: '2' };
book.model = { ...workbookSnapshot, worksheets: [writtenSheet], sheets: [writtenSheet] };
const minimalModel: ExcelTS.WorkbookModelInput = { worksheets: [writtenSheet] };
book.model = minimalModel;
book.model = { ...minimalModel, sheets: [{ id: 1 }] as const, properties: {}, calcProperties: {} };
const restoredWorksheet: ExcelTS.WorksheetModel = book.model.sheets[0]!;
void restoredWorksheet;
// @ts-expect-error Descriptors cannot replace the worksheet bodies.
book.model = { sheets: [{ id: 1 }] };
// @ts-expect-error The worksheet body needs more than a tab identifier.
book.model = { worksheets: [{ id: 1 }] };
// @ts-expect-error Tab IDs must be numeric.
book.model = { ...minimalModel, sheets: [{ id: '1' }] };
// @ts-expect-error A complete snapshot still requires settings and worksheet models.
const incompleteSnapshot: ExcelTS.WorkbookModel = minimalModel;
void incompleteSnapshot;
const loadedMargins: ExcelTS.Margins | undefined = sheet.model.pageSetup.margins;
void loadedMargins;
// @ts-expect-error Null is an ExcelJS model input only.
sheet.pageSetup.margins = null;
// @ts-expect-error Margin records must have numeric dimensions.
writtenSheet.pageSetup.margins = { left: 'wide' };
const writtenRule = writtenSheet.conditionalFormattings[0]!.rules[0]!;
// @ts-expect-error Workbook-local format IDs are numeric.
writtenRule.style = { numFmt: '0.00', numFmtId: '2' };
// @ts-expect-error Writer IDs are not part of live conditional styles.
void sheet.conditionalFormattings[0]!.rules[0]!.style?.numFmtId;
const restoredTableRows: readonly (readonly import('@thegu/excelts').CellValue[])[] =
  sheet.model.tables[0]!.rows;
const breakStart: number = sheet.model.rowBreaks[0]!.min;
void [restoredTableRows, breakStart];
// @ts-expect-error Imported page break bounds are numeric.
sheet.model = { ...loadedSheet, rowBreaks: [{ id: 4, max: '16838', man: 1 }] };
// @ts-expect-error A draft with an explicit top-left ref must supply its rows.
sheet.model = { ...loadedSheet, tables: [{ ...loadedSheet.tables[0]!, ref: 'A1' }] };
const namedAmount: import('@thegu/excelts').DefinedNameConstant = {
  name: 'Amount',
  value: -125,
  comment: 'Tax & fee',
};
workbookSnapshot.definedNameConstants = [namedAmount, { name: 'Enabled', value: false }];
worksheetSnapshot.definedNameConstants = [{ name: 'Caption', value: 'January', hidden: true }];
const namedRevenue: import('@thegu/excelts').DefinedNameFormula = {
  name: 'Revenue',
  formula: 'Amount*2',
  hidden: false,
  comment: 'Annual',
};
workbookSnapshot.definedNameFormulas = [namedRevenue];
worksheetSnapshot.definedNameFormulas = [{ name: 'Summary', formula: 'SUM(A1:A4)' }];
// @ts-expect-error A defined formula stores text.
namedRevenue.formula = 42;
// @ts-expect-error A literal requires a constant record.
worksheetSnapshot.definedNameFormulas = [namedAmount];
// @ts-expect-error Constants cannot carry formula objects.
namedAmount.value = { formula: '1+1' };
// @ts-expect-error Name visibility must be a boolean.
worksheetSnapshot.definedNameConstants[0]!.hidden = 1;
const scopedRate: import('@thegu/excelts').LocalDefinedName = {
  name: 'Rate',
  ranges: ['East!$A$1'],
  hidden: true,
  comment: 'Sheet rate',
};
worksheetSnapshot.localDefinedNames = [scopedRate];
// @ts-expect-error Scoped ranges use qualified strings.
worksheetSnapshot.localDefinedNames[0]!.ranges.push(1);
// @ts-expect-error Visibility must be boolean.
worksheetSnapshot.localDefinedNames[0]!.hidden = 'true';
worksheetSnapshot.autoFilter = 'A1:B5';
worksheetSnapshot.autoFilterCriteria = {
  ref: 'A1:B5',
  columns: [{ colId: 0, showButton: true, filters: { values: ['R&D'], blank: true } }],
};
// @ts-expect-error Filter choices are text, including numbers displayed as text.
worksheetSnapshot.autoFilterCriteria.columns[0]?.filters?.values.push(10);
worksheetSnapshot.name = 'Changed';
sheet.model = worksheetSnapshot;
new Workbook().model = workbookSnapshot;

book.clearThemes();
const themeSource: string | undefined = workbookSnapshot.themes?.theme1;
if (themeSource) book.model = { ...workbookSnapshot, themes: { theme1: themeSource } };
void book.xlsx.readFile('theme.xlsx', { limits: { maxThemeBytes: 100000 } });
book.defaultFont = { name: 'Arial', size: 10 };
const defaultFontName: string | undefined = book.defaultFont.name;
book.defaultFont = undefined;
new stream.xlsx.WorkbookWriter({ useStyles: true }).defaultFont = { size: 9 };
book.model = { ...workbookSnapshot, defaultFont: { name: defaultFontName ?? 'Arial' } };
const loadedCellStyles: ExcelTS.NamedCellStyle[] = workbookSnapshot.cellStyles ?? [];
const cellStyleName: string | undefined = loadedCellStyles[0]?.name;
const paletteColor: string | undefined = workbookSnapshot.indexedColors?.[0];
void [cellStyleName, paletteColor, sheet.getCell('A1').model.style.quotePrefix];
// @ts-expect-error A cell reports its cell style on a model only.
void sheet.getCell('A1').style.cellStyle;
// @ts-expect-error A default font is a font, not its name.
book.defaultFont = 'Arial';

const link = sheet.getCell('C9');
link.merge(sheet.getCell('A9'), true);
link.unmerge();
link.addMergeRef();
link.releaseMergeRef();
link.release();
link.destroy();
row.commit();
sheet.commit();
row.destroy();

import { stream } from '@thegu/excelts';
const compression: Partial<stream.xlsx.ZlibOptions> = { level: 5 };
const streamZip: Partial<stream.xlsx.ArchiverZipOptions> = { zlib: compression };
const writerOptions: stream.xlsx.WorkbookStreamWriterOptions = {
  creator: 'Author',
  lastModifiedBy: 'Editor',
  created: new Date(),
  modified: new Date(),
  lastPrinted: new Date(),
  useSharedStrings: true,
  useStyles: true,
  zip: streamZip,
  maxImplicitStyleCells: 12_000,
};
const streamWriter: stream.xlsx.WorkbookWriter = new ExcelTS.stream.xlsx.WorkbookWriter(
  writerOptions,
);
streamWriter.model = workbookSnapshot;
streamWriter.model = minimalModel;
const writerSnapshot: ExcelTS.WorkbookModel = streamWriter.model;
void writerSnapshot;
// @ts-expect-error A detached writer assignment must still be a valid workbook input.
streamWriter.model = { worksheets: [{ id: 1 }] };
const readyWriter: Promise<[void, void]> = streamWriter.promise;
const configuredZip: Readonly<stream.xlsx.ArchiverZipOptions> | undefined = streamWriter.zipOptions;
const zipLevel: number | undefined = streamWriter.zipOptions?.zlib.level;
void [readyWriter, configuredZip, zipLevel];
// @ts-expect-error Settings are a snapshot of the encoder configuration.
streamWriter.zipOptions!.zlib.level = 8;
// @ts-expect-error The startup promise belongs to the writer.
streamWriter.promise = Promise.resolve([undefined, undefined]);
// @ts-expect-error The writer accepts dates, not serialized timestamps.
new ExcelTS.stream.xlsx.WorkbookWriter({ created: '2020-01-01' });
const firstBytes: Uint8Array | undefined = streamWriter.stream.read?.(4);
declare const reportSink: NonNullable<stream.xlsx.WorkbookStreamWriterOptions['stream']>;
const destination = streamWriter.stream.pipe?.(reportSink, { end: false });
streamWriter.stream.unpipe?.(destination);
const paused: boolean | undefined = streamWriter.stream.paused;
const isPaused: boolean | undefined = streamWriter.stream.isPaused?.();
const memoryBlock: number | undefined = streamWriter.stream.bufSize;
const memoryBatch: boolean | undefined = streamWriter.stream.batch;
void [memoryBlock, memoryBatch];
streamWriter.stream.cork?.();
const corked: boolean | undefined = streamWriter.stream.corked;
streamWriter.stream.uncork?.();
streamWriter.stream.setEncoding?.('hex');
const outputEncoding: string | null | undefined = streamWriter.stream.encoding;
void [corked, outputEncoding];
streamWriter.stream.pause?.();
streamWriter.stream.resume?.();
const countChunk = (chunk: Uint8Array) => chunk.byteLength;
streamWriter.stream.on?.('data', countChunk);
streamWriter.stream.removeListener('data', countChunk);
streamWriter.stream.prependListener?.('readable', () => streamWriter.stream.toBuffer?.());
streamWriter.stream.once('data', (chunk) => chunk.subarray(0, 4));
streamWriter.stream.once('error', (error) => error.message);
const remainingBytes: Uint8Array | undefined = streamWriter.stream.read?.(0);
const outputSnapshot: Uint8Array | null | undefined = streamWriter.stream.toBuffer?.();
void [firstBytes, remainingBytes, outputSnapshot, paused, isPaused];
const registeredImage: string | undefined = streamWriter.media[streamWriter.addImage(pixel)]?.name;
void registeredImage;
const mediaArchives: Promise<(typeof streamWriter.zip)[]> = streamWriter.addMedia();
const archiveBytes: number = streamWriter.zip.pointer();
streamWriter.zip
  .on('entry', (entry) => entry.name.toUpperCase())
  .on('progress', (p) => p.entries.processed.toFixed())
  .on('data', (data) => data.subarray(0, 1))
  .once('error', (error) => error.message);
void [mediaArchives, archiveBytes];
// @ts-expect-error The workbook owns all ZIP entries.
streamWriter.zip.append('arbitrary');
const streamSheet: stream.xlsx.WorksheetWriter = streamWriter.addWorksheet('Shared', {
  autoFilter: { from: 'A1', to: { row: 4, column: 2 } },
  tabColor: { indexed: 7 },
  useSharedStrings: true,
});
streamWriter.addWorksheet('Inline', { useSharedStrings: false });
// @ts-expect-error Shared strings are enabled with a boolean.
streamWriter.addWorksheet('Invalid', { useSharedStrings: 'yes' });
streamWriter.useSharedStrings = true;
streamSheet.useSharedStrings = streamWriter.useSharedStrings;
streamSheet.addRow([1, 'hello']).commit();
const emittedId: string | undefined = streamSheet.rId;
const streamRules: readonly ExcelTS.ConditionalFormattingOptions[] =
  streamSheet.conditionalFormatting;
void [emittedId, streamRules];
// @ts-expect-error Relationships are assigned by the package writer.
streamSheet.rId = 'manual';
streamSheet.conditionalFormatting.push({
  ref: 'A1',
  rules: [{ type: 'expression', formulae: ['TRUE'] }],
});
streamSheet.conditionalFormatting[0]!.rules[0]!.priority = 7;
sheet.conditionalFormattings = [conditional];
sheet.conditionalFormattings[0]!.ref = 'C1:C5';
sheet.addConditionalFormatting({
  ref: 'A1',
  rules: [{ type: 'expression', formulae: ['TRUE'] }],
} as const);
const styleXml: string = streamWriter.styles.xml;
const stylePreview: string = streamWriter.styles.toXml();
const styleDefault: string = streamWriter.styles.toXml(null);
void [styleXml, stylePreview, styleDefault];
const parts: string[] = [];
const rendered: void = streamWriter.styles.render({ writeXml: (xml) => parts.push(xml) }, null);
streamWriter.styles.prepare({}, {});
streamWriter.styles.reconcile();
void rendered;
// @ts-expect-error Render requires a synchronous XML sink.
streamWriter.styles.render({ write: (xml: string) => parts.push(xml) });
// @ts-expect-error External transform models are unsupported.
streamWriter.styles.render({ writeXml: (xml) => parts.push(xml) }, {});
// @ts-expect-error The writer owns the registry.
streamWriter.styles.xml = '';
// @ts-expect-error Caller-supplied style transform models are unsupported.
streamWriter.styles.toXml({ fonts: [] });
const styleIndex: number = streamWriter.styles.addStyleModel(
  { numFmt: '0.00' },
  ExcelTS.ValueType.Number,
);
const registeredFormat: ExcelTS.CellStyle | null = streamWriter.styles.getStyleModel(styleIndex);
const differentialIndex: number = streamWriter.styles.addDxfStyle({ font: { italic: true } });
const assignedFormatId: number | undefined =
  streamWriter.styles.getDxfStyle(differentialIndex)?.numFmtId;
void [registeredFormat, assignedFormatId];
// @ts-expect-error Number formats are strings.
streamWriter.styles.addStyleModel({ numFmt: 1 });
const stringTable = streamWriter.sharedStrings;
const labelIndex: number = stringTable.add(rich);
const labelValue = stringTable.getString(labelIndex);
if (labelValue && typeof labelValue !== 'string') {
  // @ts-expect-error Committed string records are immutable.
  labelValue.richText[0]!.text = 'late';
}
const counts: number[] = [stringTable.count, stringTable.totalRefs];
const commentName: string | undefined = streamWriter.commentRefs[0]?.commentName;
void [labelValue, counts, commentName];
// @ts-expect-error Use add to register a validated string.
stringTable.values.push('bad');
// @ts-expect-error Formula cells cannot be added to the string table.
stringTable.add({ formula: 'A1' });
// @ts-expect-error Comment parts are assigned when rows are released.
streamWriter.commentRefs[0]!.vmlDrawing = 'manual';
const writerStatus: boolean[] = [
  streamSheet.committed,
  streamSheet.hasComments,
  streamSheet.startedData,
];
void writerStatus;
// @ts-expect-error Worksheet status is read-only.
streamSheet.committed = false;
// @ts-expect-error The setting takes a boolean.
streamSheet.useSharedStrings = 1;
const fragmentStream: stream.xlsx.WorksheetStream = streamSheet.stream;
const sameStream: stream.xlsx.WorksheetStream = fragmentStream.destroy();
const wasDestroyed: boolean = sameStream.destroyed;
fragmentStream.destroy(null, (error) => error?.message);
fragmentStream.on('error', (error) => error.message).once('close', () => {});
fragmentStream.destroy(new Error('observed'), (error) => error?.name);
void wasDestroyed;
// @ts-expect-error Stream errors must be Error objects.
fragmentStream.destroy('bad');
// @ts-expect-error A successful destroy passes null.
fragmentStream.destroy(undefined, (error: Error) => error.message);
const pipeResult: void = fragmentStream.pipe(reportSink);
const detachResult: void = fragmentStream.unpipe(reportSink);
void [pipeResult, detachResult];
fragmentStream.unpipe();
// @ts-expect-error Worksheet pipes require a destination.
fragmentStream.pipe();
const rowBlock: number = fragmentStream.bufSize;
const rowBatch: boolean = fragmentStream.batch;
const xmlSnapshot: Uint8Array | null = fragmentStream.toBuffer();
const observedPrefix: Uint8Array = fragmentStream.read(128);
const observedRemainder: Uint8Array = fragmentStream.read();
void [rowBlock, rowBatch, xmlSnapshot, observedPrefix, observedRemainder];
// @ts-expect-error Worksheet read sizes must be numbers.
fragmentStream.read('12');
// @ts-expect-error A snapshot can be absent.
const alwaysBytes: Uint8Array = fragmentStream.toBuffer();
void alwaysBytes;
// @ts-expect-error The buffer size is read-only.
fragmentStream.bufSize = 512;
fragmentStream.cork();
const fragmentCorked: boolean = fragmentStream.corked;
fragmentStream.uncork();
fragmentStream.setEncoding('hex');
const fragmentEncoding: string | null = fragmentStream.encoding;
fragmentStream.setEncoding(null);
void [fragmentCorked, fragmentEncoding];
// @ts-expect-error Cork state is read-only.
fragmentStream.corked = false;
fragmentStream.once('finish', () => {}).on('zipped', () => {});
const fragmentResult: Promise<boolean> = fragmentStream.write('<row r="2"/>');
void fragmentResult;
void fragmentStream.write(new TextEncoder().encode('<row r="3"'));
void fragmentStream.write(new TextEncoder().encode('/>').buffer);
const encodedWrite: Promise<boolean> = fragmentStream.write('PHJvdyByPSI0Ii8+', 'base64');
void encodedWrite;
void fragmentStream.write('<row r="5"/>', 'UTF-8');
void fragmentStream.write(new Uint8Array(), 'latin1');
void fragmentStream.write('PHJvdyByPSI2Ii8-', 'base64url');
fragmentStream.end('3c726f7720723d2237222f3e', 'hex');
// @ts-expect-error Only recognized string encodings are accepted.
void fragmentStream.write('abc', 'utf7');
// @ts-expect-error End uses the same encoding labels as write.
fragmentStream.end('abc', 'utf16be');
// @ts-expect-error Worksheet row fragments must be XML strings or bytes.
void fragmentStream.write(1);
// @ts-expect-error Document worksheets do not have a row fragment stream.
void sheet.stream;
void streamWriter.commit();
// @ts-expect-error Streaming compression level must be numeric.
new stream.xlsx.WorkbookWriter({ zip: { zlib: { level: 'fast' } } });

const readerModes: {
  readonly worksheets: readonly ['emit', 'ignore'];
  readonly sharedStrings: readonly ['cache', 'emit', 'ignore'];
  readonly hyperlinks: readonly ['cache', 'emit', 'ignore'];
  readonly styles: readonly ['cache', 'ignore'];
  readonly entries: readonly ['emit', 'ignore'];
} = ExcelTS.stream.xlsx.WorkbookReader.Options;
void readerModes;
const streamReadOptions: stream.xlsx.WorkbookStreamReaderOptions = {
  styles: 'cache',
  entries: 'emit',
  sharedStrings: 'emit',
};
const streamReader: stream.xlsx.WorkbookReader = new ExcelTS.stream.xlsx.WorkbookReader(
  'report.xlsx',
  streamReadOptions,
);
const currentModel = streamReader.model;
const readerPart: ExcelTS.WorkbookPart | undefined =
  currentModel && 'worksheets' in currentModel ? undefined : currentModel;
if (currentModel && 'worksheets' in currentModel) {
  const documentModel: ExcelTS.WorkbookModel = currentModel;
  book.model = documentModel;
}
const readerTab: ExcelTS.PartSheet | undefined = readerPart?.sheets?.[0];
const relation: string | undefined = readerTab?.rId;
const namedPart: ExcelTS.PartName | undefined = readerPart?.definedNames?.[0];
const readerOwner: stream.xlsx.WorkbookReader = streamReader.xlsx.workbook;
const linkedOwner: stream.xlsx.WorkbookReader = streamReader.csv.workbook;
const knownSheetOwner: Workbook = book.getWorksheet('Extra')!.workbook;
const knownTab: ExcelTS.WorksheetModel = book.worksheets[0]!.workbook.model.sheets[0]!;
void [relation, namedPart, readerOwner, linkedOwner, knownSheetOwner, knownTab];
streamReader.model = readerPart;
// @ts-expect-error Streaming descriptors do not contain the row collection.
void readerTab?.rows;
// @ts-expect-error The streamed workbook part is not a document snapshot.
book.model = readerPart;
for (const owner of [book, streamReader, streamWriter]) {
  owner.properties = { date1904: true };
  // @ts-expect-error Calendar flags must be boolean.
  owner.properties = { date1904: 'true' };
}
streamReader.on('shared-strings', ({ index, text }) => {
  const offset: number = index;
  if (typeof text !== 'string') void text.richText;
  void offset;
});
for await (const item of streamReader.parse()) {
  if (item.eventType === 'hyperlinks') {
    const owner: stream.xlsx.WorkbookReader = item.value.workbook;
    const source: AsyncIterable<Uint8Array> = item.value.iterator;
    const options: stream.xlsx.WorkbookStreamReaderOptions = item.value.options;
    void [owner, source, options];
  }
  if (item.eventType === 'shared-strings') {
    const offset: number = item.value.index;
    const direct: typeof item.value.text = item.text;
    void [offset, direct];
  }
}
streamReader.on('worksheet', (s) => s.on('row', (r) => void r.values));
for await (const s of streamReader) {
  const streamOwner: stream.xlsx.WorkbookReader = s.workbook;
  void streamOwner;
  const archivedXml: AsyncIterable<Uint8Array> = s.iterator;
  void archivedXml;
  const column: import('@thegu/excelts').Column = s.getColumn(2);
  for await (const r of s) void r.getCell(column.number).text;
}
const sheetReaderOptions = {
  workbook: book,
  id: 1,
  entry: (async function* () {
    yield new Uint8Array();
  })(),
  options: streamReadOptions,
} satisfies stream.xlsx.WorksheetReaderOptions;
const sheetReader = new stream.xlsx.WorksheetReader(sheetReaderOptions);
void sheetReader.parse();
const cachedFormat: ExcelTS.CellStyle | null = streamReader.styles.getStyleModel(1);
const readerFormat = streamReader.styles.getDxfStyle(0)?.numFmt;
const differentialCode: string | undefined =
  typeof readerFormat === 'string' ? readerFormat : readerFormat?.formatCode;
const localStyleId: number = streamReader.styles.addStyleModel({}, ExcelTS.ValueType.Date);
const localDxfId: number = streamReader.styles.addDxfStyle({ numFmt: '0.00' });
void [localStyleId, localDxfId];
const readerXml: string = streamReader.styles.xml;
const readerXmlPreview: string = streamReader.styles.toXml(null);
streamReader.styles.render({
  writeXml(xml) {
    parts.push(xml);
  },
});
streamReader.styles.prepare({});
streamReader.styles.reconcile({});
void [cachedFormat, differentialCode, readerXml, readerXmlPreview];
// @ts-expect-error External style models are unsupported.
streamReader.styles.toXml({ fonts: [] });
// @ts-expect-error The reader style view is read-only.
streamReader.styles.xml = '';
// @ts-expect-error Registration requires a format string.
streamReader.styles.addStyleModel({ numFmt: 1 });
// @ts-expect-error Differential registrations also require a format string.
streamReader.styles.addDxfStyle({ numFmt: 1 });
const inputBytes: AsyncIterable<Uint8Array> | undefined = streamReader.stream;
const relationshipTarget: string | undefined = streamReader.workbookRels?.[0]?.Target;
const directReader = new stream.xlsx.WorksheetReader({
  workbook: book,
  id: 2,
  iterator: sheetReader.iterator,
  options: { worksheets: 'emit' },
});
const sourceBytes: AsyncIterable<Uint8Array> = directReader.iterator;
void [inputBytes, relationshipTarget, sourceBytes];
declare const sheetText: AsyncIterable<string>;
declare const sheetChunks: AsyncIterable<string | Uint8Array>;
const textReader = new stream.xlsx.WorksheetReader({ workbook: book, id: 4, iterator: sheetText });
const originalText: AsyncIterable<string> = textReader.iterator;
const mixedReader = new stream.xlsx.WorksheetReader({
  workbook: book,
  id: 5,
  entry: sheetChunks,
  options: {},
});
const mixedSource: typeof sheetChunks = mixedReader.iterator;
const generalReader: stream.xlsx.WorksheetReader = mixedReader;
textReader.on('row', function (row) {
  const source: typeof sheetText = this.iterator;
  void [source, row.number];
});
// @ts-expect-error Registration requires a row listener.
textReader.on('row', (n: number) => void n);
// @ts-expect-error A text source is not a binary ZIP member.
const wrongSource: AsyncIterable<Uint8Array> = textReader.iterator;
// @ts-expect-error A worksheet XML source must be a stream.
new stream.xlsx.WorksheetReader({ workbook: book, id: 6, iterator: 'sheet1.xml' });
void [originalText, mixedSource, generalReader, wrongSource];
const linkReader = new stream.xlsx.WorksheetReader({
  workbook: book,
  id: 9,
  iterator: sheetChunks,
  options: { worksheets: 'ignore', hyperlinks: 'cache' },
});
const cachedRangeId: string | undefined = linkReader.hyperlinks?.['A1:B2']?.rId;
const rejectReaderDestroy: () => never = () => linkReader.destroy();
const rejectWriterDestroy: () => never = () => streamSheet.destroy();
void [cachedRangeId, rejectReaderDestroy, rejectWriterDestroy];
const cachedLinkId: string | undefined = linkReader.hyperlinks?.A3?.rId;
// @ts-expect-error The cache may be absent before parsing or outside cache mode.
void linkReader.hyperlinks.A3;
linkReader.on('hyperlink', (link) => {
  const address: string = link.ref;
  void address;
});
void cachedLinkId;
const directLabels = new stream.xlsx.WorksheetReader({
  workbook: streamReader,
  id: 1,
  iterator: sheetChunks,
  options: { worksheets: 'emit' },
});
directLabels.on('row', (row) => {
  const format: string | undefined = row.getCell(1).numFmt;
  const value = row.getCell(2).value;
  if (value instanceof Date) void value.getUTCFullYear();
  void format;
});
for await (const row of directLabels) {
  const value = row.getCell(1).value;
  if (value && typeof value === 'object' && 'sharedString' in value) {
    const index: number = value.sharedString;
    const label = streamReader.sharedStrings?.[index];
    if (label && typeof label !== 'string') void label.richText;
  }
}
// @ts-expect-error A relationship snapshot cannot redirect a worksheet.
streamReader.workbookRels![0]!.Target = 'another.xml';
// @ts-expect-error A worksheet source is required.
new stream.xlsx.WorksheetReader({ workbook: book, id: 3, options: {} });
streamReader.prependOnceListener('worksheet', function (s) {
  this.removeAllListeners('worksheet');
  s.prependListener('row', function (row) {
    void this.getColumn(row.number);
  });
  s.rawListeners('row').forEach((fn) => s.off('row', fn));
});
streamReader.addListener('finished', () => {}).setMaxListeners(12);
const streamSignal = Symbol('progress');
streamReader.on(streamSignal, (value) => void value).emit(streamSignal, 1);
void streamReader.listeners('worksheet');
void streamReader.eventNames();
void streamReader.listenerCount('finished');
// @ts-expect-error Worksheet events require a worksheet reader.
streamReader.emit('worksheet', 123);
// @ts-expect-error A row listener receives a Row.
sheetReader.on('row', (n: number) => void n);
// @ts-expect-error Reader styles have no emit mode.
new stream.xlsx.WorkbookReader('report.xlsx', { styles: 'emit' });

import { ModelContainer, config, type Buffer as ExcelBuffer, type RowValues } from '@thegu/excelts';
const bufferData: ExcelBuffer = await book.xlsx.writeBuffer();
const arrayData: ExcelBuffer = new ArrayBuffer(4);
void book.xlsx.load(bufferData.slice(0, bufferData.byteLength));
book.addImage({ extension: 'png', buffer: arrayData });
const modelBox = new ModelContainer(book.model);
const modelOwner: ModelContainer = modelBox.xlsx.workbook;
void modelOwner;
// @ts-expect-error A model container owns its own XLSX adapter.
const wrongOwner: Workbook = modelBox.xlsx.workbook;
void wrongOwner;
const again: Promise<ModelContainer> = modelBox.xlsx.load(bufferData);
void again;
declare const xmlPart: AsyncIterable<Uint8Array>;
const tabId: string | undefined = (await book.xlsx.parseWorkbook(xmlPart)).sheets?.[0]?.rId;
const target: string | undefined = (await modelBox.xlsx.parseRels(xmlPart))[0]?.Target;
const sharedCount: number = (
  await book.xlsx.parseSharedStrings(xmlPart, { limits: { maxSharedStrings: 100 } })
).count;
void [tabId, target, sharedCount];
declare const xmlText: AsyncIterable<string>;
declare const xmlMixed: AsyncIterable<string | Uint8Array>;
void book.xlsx.parseWorkbook(xmlText);
void modelBox.xlsx.parseSharedStrings(xmlMixed);
void book.xlsx.parseRels(xmlMixed);
// @ts-expect-error Standalone XML part readers require a stream, not a filename.
void book.xlsx.parseRels('workbook.xml.rels');
config.setValue('promise', Promise);
class CustomPromise<T> extends Promise<T> {}
ExcelTS.config.setValue('promise', CustomPromise);
// @ts-expect-error Only the legacy promise configuration key is supported.
config.setValue('date', Promise);
const detached: RowValues = [1, 2];
detached.push(3);
sheet.addRows([detached, null, undefined]);
sheet.getRow(1).values = null;
sheet.tabColor = { argb: 'FF010203' };
const escaped: string = sheet.getCell('A1').html;
void escaped;
sheet.dimensions.setTLBR('A1', 'B2');
sheet.dimensions.setTLBR(2, 2, 1, 1, 'Sheet');
sheet.dimensions.forEachAddress((address, r, c) => void [address, r, c]);

const runtimeMatrix = book.definedNames.getMatrix('Sample');
runtimeMatrix.addCellEx({ sheetName: 'Users', top: 2, left: 1, bottom: 4, right: 2 });
runtimeMatrix.spliceRows('Users', 1, 0, 1);
runtimeMatrix.forEachInSheet('Users', (cell, r, c) => void [cell.address, r, c]);
book.definedNames.normaliseMatrix(runtimeMatrix, 'Users');
const runtimeGrid = runtimeMatrix.findSheet('Users!A3', true)!;
runtimeGrid[3] = [undefined, runtimeMatrix.getCell('Users!A3')];
const matrixPoint: import('@thegu/excelts').MatrixAddress | undefined = runtimeGrid[3]?.[1];
delete runtimeGrid[3];
runtimeGrid.length = 4;
void matrixPoint;
book.definedNames.spliceColumns('Users', 1, 0, 1);
const runtimeTable = sheet.getTable('Sample');
if (runtimeTable) {
  const state: import('@thegu/excelts').TableModel = runtimeTable.model;
  runtimeTable.model = state;
  runtimeTable.validate();
  runtimeTable.cacheState();
  runtimeTable.load(sheet);
  runtimeTable.store();
  void runtimeTable.getFormula(runtimeTable.getColumn(1));
}

sheet.getCell('D4').value = { text: 'Sheet2', hyperlink: "#'Sheet2'!A1", tooltip: 'Details' };

const partSink: import('@thegu/excelts').XlsxPartSink = {
  append(data, { name }) {
    const payload: string | Uint8Array = data;
    void [payload, name];
  },
};
const partsModel = book.model;
book.xlsx.prepareModel(partsModel, { useStyles: true });
const preparedFlag: boolean | undefined = partsModel.useStyles;
void preparedFlag;
const partResult: Promise<void> = modelBox.xlsx.addOfficeRels(partSink);
void partResult;
void book.xlsx.addCore(partSink, { creator: 'Ada' });
void book.xlsx.addApp(partSink, { worksheets: [{ name: 'Data' }] });
void book.xlsx.addWorkbook(partSink, partsModel);
void book.xlsx.addWorkbookRels(partSink, partsModel);
void book.xlsx.addContentTypes(partSink, partsModel);
void book.xlsx.addSharedStrings(partSink, partsModel);
void book.xlsx.addStyles(partSink, partsModel);
void book.xlsx.addThemes(partSink, partsModel);
void book.xlsx.addMedia(partSink, partsModel);
void book.xlsx.addWorksheets(partSink, partsModel);
const drawResult: void = book.xlsx.addDrawings(partSink, partsModel);
const tableResult: void = book.xlsx.addTables(partSink, partsModel);
void [drawResult, tableResult];
// @ts-expect-error An archive destination must implement append.
void book.xlsx.addCore({}, partsModel);
// @ts-expect-error Preparation uses boolean flags.
book.xlsx.prepareModel(partsModel, { useStyles: 0 });

book.language = 'th-TH';
book.revision = 42;
book.contentStatus = 'Reviewed';
book.revision = 'r2';
book.revision = new Date();
// @ts-expect-error Revision accepts text, a number or a date.
book.revision = true;

const intermediate: import('@thegu/excelts').XlsxReconcileModel = {
  ...(await book.xlsx.parseWorkbook(xmlPart)),
  workbookRels: await book.xlsx.parseRels(xmlPart),
  sharedStrings: await book.xlsx.parseSharedStrings(xmlPart),
  worksheetHash: { 'xl/worksheets/sheet1.xml': { sheetNo: 1, rows: [] } },
};
const reconciled: void = modelBox.xlsx.reconcile(intermediate, { limits: { maxCells: 10 } });
void reconciled;
// @ts-expect-error raw XML is not a parser record graph.
book.xlsx.reconcile('xml');

const csvCallback: import('@thegu/excelts').CsvWriteOptions = {
  formatterOptions: {
    transform(input, done) {
      done(null, input);
    },
  },
};
void book.csv.writeBuffer(csvCallback);
// @ts-expect-error Callback-only transforms must be given a completion function.
csvCallback.formatterOptions!.transform!(['a']);
const directFormatter: import('@thegu/excelts').FastCsvFormatterOptionsArgs = {
  transform: (input) => input,
};
void directFormatter.transform!(['a']);
void directFormatter.transform!({ sku: 'a' });
void book.csv.writeBuffer({
  formatterOptions: { transform: async ([key, qty]) => ({ key, qty }) },
});

const tableTheme: import('@thegu/excelts').TableStyleProperties = { theme: 'TableStyleDark11' };
tableTheme.theme = 'TableStyleLight21';
tableTheme.theme = 'TableStyleMedium28';
tableTheme.theme = null;
// @ts-expect-error The last built-in dark theme is 11.
tableTheme.theme = 'TableStyleDark12';
// @ts-expect-error The last built-in light theme is 21.
tableTheme.theme = 'TableStyleLight22';
// @ts-expect-error The last built-in medium theme is 28.
tableTheme.theme = 'TableStyleMedium29';
// @ts-expect-error Zero-padded themes are not defined.
tableTheme.theme = 'TableStyleDark01';

declare const editableTableColumn: import('@thegu/excelts').TableColumn;
editableTableColumn.style = { font: { italic: true }, numFmt: '0.0000' };
const columnFormatCode: string | undefined = editableTableColumn.style?.numFmt;
void columnFormatCode;
if (editableTableColumn.style?.font?.color) {
  editableTableColumn.style.font.bold = true;
  editableTableColumn.style.font.color.argb = 'FF112233';
  editableTableColumn.style.numFmt = '0.00';
}

// A loaded conditional number format is an { id, formatCode } record, as in ExcelJS.
const ruleStyle = sheet.conditionalFormattings[0]!.rules[0]!.style!;
// @ts-expect-error A strict consumer has to narrow the loaded form.
const unnarrowedFormat: string | undefined = ruleStyle.numFmt;
const ruleFormat: string | undefined =
  typeof ruleStyle.numFmt === 'object' ? ruleStyle.numFmt.formatCode : ruleStyle.numFmt;
ruleStyle.numFmt = '0.00';
ruleStyle.numFmt = { id: 2, formatCode: '0.00' };
sheet.addConditionalFormatting({
  ref: 'A1',
  rules: [
    { type: 'expression', formulae: ['A1>0'], style: { numFmt: { id: 2, formatCode: '0.00' } } },
    { type: 'expression', formulae: ['A1>0'], style: ruleStyle },
  ],
});
sheet.conditionalFormattings = sheet.conditionalFormattings;
sheet.model = sheet.model;
book.model = book.model;
// @ts-expect-error Cell formats stay strings.
sheet.getCell('A1').numFmt = { id: 2, formatCode: '0.00' };
void [unnarrowedFormat, ruleFormat];
sheet.getCell('A1').style = ruleStyle;
sheet.getRow(1).style = ruleStyle;
sheet.getColumn(1).style = ruleStyle;
const assignedFormat: string | undefined = sheet.getCell('A1').style.numFmt;
void assignedFormat;

// Written bytes are ArrayBuffer backed, so DOM APIs take them.
void new Blob([await book.xlsx.writeBuffer(), await book.csv.writeBuffer()]);
void new Response(await book.xlsx.writeBuffer());
const writtenView: Uint8Array = await book.xlsx.writeBuffer();
const writtenBacking: ArrayBuffer = (await book.csv.writeBuffer()).buffer;
void [writtenView, writtenBacking];
const partialColumns: Partial<ExcelTS.Column>[] = [{ header: 'A', key: 'a', width: 10 }];
sheet.columns = partialColumns;
const partialCell: Partial<ExcelTS.Cell> = { value: 3 };
const partialAnchor: Partial<ExcelTS.Anchor> = { col: 1 };
const partialAdapter: Partial<Workbook['xlsx']> = {};
void [partialCell, partialAnchor, partialAdapter];

// ExcelTS extensions, so these stay out of the shared ExcelJS fixtures.
const region: ExcelTS.ColumnGroup = {
  header: '2026',
  children: [
    { header: 'Q1', key: 'q1' },
    { header: 'Half', children: [{ key: 'q2' }] },
  ],
};
sheet.columns = [{ header: 'Region', key: 'region' }, region];
sheet.columns = sheet.columns;
// @ts-expect-error Width belongs to the child columns.
sheet.columns = [{ header: 'g', width: 10, children: [] }];
// @ts-expect-error A group needs a header.
sheet.columns = [{ children: [] }];
sheet.addTable({ name: 'Wide', ref: 'H1', columns: [{ name: 'a', width: 12 }], rows: [] });
sheet.getTable('Wide')!.getColumn(0).width = 20;

const cellPicture: import('@thegu/excelts').CellImage = { imageId: 0, altText: 'Logo' };
grid.getCell('H1').value = { image: cellPicture };
grid.getCell('H2').value = { error: '#VALUE!', image: cellPicture };
grid.getCell('H3').value = { image: { imageId: 0 } };
const pictureError: import('@thegu/excelts').CellImageValue = { image: cellPicture };
const wrongPictureError: import('@thegu/excelts').CellImageValue = {
  // @ts-expect-error A picture only goes with the #VALUE! error.
  error: '#N/A',
  image: cellPicture,
};
void [pictureError, wrongPictureError];

const chartOptions: import('@thegu/excelts').ChartOptions = {
  type: 'column',
  title: 'Sales by month',
  series: [
    {
      name: { ref: 'B1' },
      categories: 'A2:A13',
      values: 'B2:B13',
      color: { theme: 4, tint: -0.25 },
    },
  ],
  stacked: 'percent',
  axes: { category: { title: 'Month' }, value: { min: 0, numFmt: '0%', gridlines: false } },
  legend: false,
  dataLabels: { value: true },
};
const newChart: import('@thegu/excelts').AddedChart = sheet.addChart(chartOptions, 'D2:K20');
sheet.addChart(newChart.options, { tl: { col: 3, row: 21 }, ext: { width: 480, height: 280 } });
// @ts-expect-error A chart needs a position.
sheet.addChart(chartOptions);
// @ts-expect-error Radar charts can only be loaded.
sheet.addChart({ type: 'radar', series: [{ values: 'B2:B13' }] }, 'D2:K20');
// @ts-expect-error The options are a frozen copy.
newChart.options.title = 'Other';
for (const chart of sheet.getCharts()) {
  const chartType: import('@thegu/excelts').ChartType | 'other' = chart.type;
  const chartValues: string | undefined = chart.options.series[0]?.values;
  // Only a new chart has everything that another new one needs.
  if (!chart.loaded) sheet.addChart(chart.options, chart.range);
  chart.range.tl.row += 1;
  const chartRemoved: boolean = sheet.removeChart(chart);
  void [chartType, chartValues, chartRemoved];
}
const chartModels: import('@thegu/excelts').ChartModel[] | undefined = sheet.model.charts;
void chartModels;

const newShape: import('@thegu/excelts').AddedShape = sheet.addShape(
  { type: 'ellipse', text: { richText: [{ text: 'a', font: { bold: true } }] }, fill: null },
  'B2:D5',
);
sheet.addShape({ textBox: true, text: 'b', line: { width: 2, style: 'dash' } }, newShape.range);
// @ts-expect-error A shape needs a position.
sheet.addShape({ type: 'rect' });
// @ts-expect-error Not a shape of the format.
sheet.addShape({ type: 'square' }, 'B2:D5');
for (const shape of sheet.getShapes()) {
  if (!shape.loaded) sheet.addShape(shape.options, shape.range);
  sheet.removeShape(shape);
}

const pivot = sheet.addPivotTable({
  ref: 'J3',
  source: { table: 'Wide' },
  rows: ['a'],
  values: [{ field: 'a', function: 'countNumbers' }],
});
const pivots: import('@thegu/excelts').PivotTable[] = sheet.getPivotTables();
sheet.removePivotTable(pivot);
// A listed one can be added again.
if (!pivots[0]!.loaded) sheet.addPivotTable(pivots[0]!);
// @ts-expect-error The source is required.
sheet.addPivotTable({ ref: 'A3' });
// @ts-expect-error Not a function of Excel.
sheet.addPivotTable({ ref: 'A3', source: 'a!A1:B2', values: [{ field: 'a', function: 'median' }] });

// Web streams are destinations of the buffered writers too.
void new ExcelTS.Workbook().xlsx.write(new WritableStream<Uint8Array>());
void new ExcelTS.Workbook().csv.write(new TransformStream<Uint8Array, Uint8Array>().writable);
declare const fileStream: WritableStream<BufferSource>;
void new ExcelTS.Workbook().xlsx.write(fileStream);
// @ts-expect-error A stream of text cannot take a workbook.
void new ExcelTS.Workbook().xlsx.write(new WritableStream<string>());
// The streaming reader takes web inputs.
new ExcelTS.stream.xlsx.WorkbookReader(new Blob());
new ExcelTS.stream.xlsx.WorkbookReader(new ReadableStream<Uint8Array>());
// The streaming writer takes a web stream.
new ExcelTS.stream.xlsx.WorkbookWriter({ stream: new TransformStream<Uint8Array>().writable });
const webWriter: stream.xlsx.WorkbookStreamWriterOptions<WritableStream<Uint8Array>> = {
  stream: new WritableStream<Uint8Array>(),
};
new ExcelTS.stream.xlsx.WorkbookWriter(webWriter);
