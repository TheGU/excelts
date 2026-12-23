import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Value examples');
const linkedWorksheet: Excel.Worksheet = workbook.addWorksheet('Sheet2');
linkedWorksheet.getCell('A1').name = 'Item.Price';
const quotedLinkedWorksheet: Excel.Worksheet = workbook.addWorksheet("O'Brien & Co");
quotedLinkedWorksheet.getCell('A1').name = '東京_円';
worksheet.getCell('B1').value = { text: 'Price', hyperlink: '#Item.Price' };
const columnLink: Excel.CellHyperlinkValue = { text: 'Columns', hyperlink: "#'Sheet2'!$C:$E" };
worksheet.getCell('H1').value = columnLink;
worksheet.getCell('H2').value = { text: 'Rows', hyperlink: '#1:3' };
const qualifiedInternalLinkCell: Excel.Cell = worksheet.getCell('B4');
qualifiedInternalLinkCell.value = { text: 'Price', hyperlink: '#Sheet2!Item.Price' };
const quotedQualifiedInternalLinkCell: Excel.Cell = worksheet.getCell('B3');
quotedQualifiedInternalLinkCell.value = {
  text: '円',
  hyperlink: "#'O''Brien & Co'!東京_円",
};
const qualifiedInternalLink: string | undefined = qualifiedInternalLinkCell.hyperlink;
const quotedQualifiedInternalLink: string | undefined = quotedQualifiedInternalLinkCell.hyperlink;
worksheet.getCell('B2').value = 3.14159;

const nullCell: Excel.Cell = worksheet.getCell('A1');
nullCell.value = null;
const numberCell: Excel.Cell = worksheet.getCell('A2');
numberCell.value = 5;
const stringCell: Excel.Cell = worksheet.getCell('A3');
stringCell.value = 'Hello, World!';
const dateCell: Excel.Cell = worksheet.getCell('A4');
// A caller may supply the Date constructor of another window.
function reportDate(Clock: DateConstructor): Date {
  return new Clock(2017, 2, 15);
}
const sharedDate = reportDate(Date);
dateCell.value = sharedDate;
const datedFormula = worksheet.getCell('C4');
datedFormula.value = { formula: 'A4', result: sharedDate };
worksheet.getCell('D4').dataValidation = {
  type: 'date',
  operator: 'greaterThan',
  formulae: [sharedDate],
};
if (datedFormula.result instanceof Date) datedFormula.result.setUTCFullYear(2025);
const hyperlinkCell: Excel.Cell = worksheet.getCell('A5');
hyperlinkCell.value = {
  text: 'www.mylink.com',
  hyperlink: 'http://www.mylink.com',
  tooltip: 'www.mylink.com',
};
const internalLinkCell: Excel.Cell = worksheet.getCell('A6');
internalLinkCell.value = { text: 'Sheet2', hyperlink: "#'Sheet2'!A1" };
const booleanCell: Excel.Cell = worksheet.getCell('A7');
booleanCell.value = true;
const falseCell: Excel.Cell = worksheet.getCell('A8');
falseCell.value = false;

const errors: Excel.CellErrorValue[] = [
  { error: Excel.ErrorValue.NotApplicable },
  { error: Excel.ErrorValue.Ref },
  { error: Excel.ErrorValue.Name },
  { error: Excel.ErrorValue.DivZero },
  { error: Excel.ErrorValue.Null },
  { error: Excel.ErrorValue.Value },
  { error: Excel.ErrorValue.Num },
];
const errorCells: Excel.Cell[] = errors.map((error, index) => {
  const cell: Excel.Cell = worksheet.getCell(index + 9, 1);
  cell.value = error;
  return cell;
});

const sharedError: Excel.CellErrorValue = { error: Excel.ErrorValue.NotApplicable };
worksheet.getCell('C1').value = sharedError;
worksheet.getCell('D1').value = { formula: 'NA()', result: sharedError };
worksheet.getCell('E1').value = { formula: '1/0', result: sharedError };
const copiedErrors = new Excel.Workbook();
copiedErrors.model = structuredClone(workbook.model);
const errorSheet = copiedErrors.getWorksheet('Value examples')!;
const direct = errorSheet.getCell('C1').value;
if (direct && typeof direct === 'object' && 'error' in direct)
  direct.error = Excel.ErrorValue.DivZero;
const cached = errorSheet.getCell('D1').result;
if (cached && typeof cached === 'object' && 'error' in cached) cached.error = Excel.ErrorValue.Ref;
const edited = errorSheet.getCell('E1').value;
if (
  edited &&
  typeof edited === 'object' &&
  'result' in edited &&
  edited.result &&
  typeof edited.result === 'object' &&
  'error' in edited.result
)
  edited.result.error = Excel.ErrorValue.Num;

const values: Excel.CellValue[] = [
  nullCell.value,
  numberCell.value,
  stringCell.value,
  dateCell.value,
  hyperlinkCell.value,
  internalLinkCell.value,
  booleanCell.value,
  falseCell.value,
  ...errorCells.map((cell) => cell.value),
];
const types: Excel.ValueType[] = [
  nullCell.type,
  numberCell.type,
  stringCell.type,
  dateCell.type,
  hyperlinkCell.type,
  internalLinkCell.type,
  booleanCell.type,
  falseCell.type,
  ...errorCells.map((cell) => cell.type),
];
const linkLabel: string = hyperlinkCell.text;
const internalLinkLabel: string = internalLinkCell.text;
void [
  values,
  types,
  linkLabel,
  internalLinkLabel,
  qualifiedInternalLink,
  quotedQualifiedInternalLink,
];

// Formula and hyperlink getters return editable records for reassignment.
const changedError: Excel.CellErrorValue = { error: Excel.ErrorValue.NotApplicable };
changedError.error = Excel.ErrorValue.Ref;
const changedFormula: Excel.CellFormulaValue = { formula: 'A1' };
changedFormula.formula = 'A2';
changedFormula.result = changedError;
changedFormula.date1904 = true;
const changedShared: Excel.CellSharedFormulaValue = { sharedFormula: 'A1' };
changedShared.sharedFormula = 'A2';
changedShared.date1904 = false;
const changedLink: Excel.CellHyperlinkValue = { text: 'Before', hyperlink: '#Sheet2!A1' };
changedLink.text = 'After';
changedLink.hyperlink = '#Sheet2!A2';
changedLink.tooltip = 'Second row';
hyperlinkCell.value = changedLink;
const returnedLink = hyperlinkCell.value;
if (returnedLink && typeof returnedLink === 'object' && 'hyperlink' in returnedLink) {
  returnedLink.tooltip = 'Go to row 2';
  hyperlinkCell.value = returnedLink;
}
