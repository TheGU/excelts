import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();

// Formula values and convenience getters.
const formulaWorksheet: Excel.Worksheet = workbook.addWorksheet('Formula values');
formulaWorksheet.getCell('A3').value = { formula: 'A1+A2', result: 7 };
formulaWorksheet.getCell('B3').value = { formula: 'SUM(B1,B2)', result: 7 };
const formula: string | undefined = formulaWorksheet.getCell('A3').formula;
const result: Excel.CellValue | undefined = formulaWorksheet.getCell('A3').result;

// Shared master range, explicit follower and translated getter.
const sharedWorksheet: Excel.Worksheet = workbook.addWorksheet('Shared formulas');
const sharedMaster: {
  formula: string;
  result: number;
  shareType: 'shared';
  ref: string;
} = {
  formula: 'A1',
  result: 10,
  shareType: 'shared',
  ref: 'A2:B3',
};
sharedWorksheet.getCell('A2').value = sharedMaster;
const sharedFollower: Excel.CellSharedFormulaValue = { sharedFormula: 'A2', result: 10 };
sharedWorksheet.getCell('B2').value = sharedFollower;
const explicitExpression: Excel.CellSharedFormulaValue = {
  sharedFormula: 'A2',
  formula: 'Z1+9',
  result: 4,
};
sharedWorksheet.getCell('B3').value = explicitExpression;
const ownExpression: string | undefined = explicitExpression.formula;
void ownExpression;
const translatedFormula: string | undefined = sharedWorksheet.getCell('B2').formula;

// A defined name can contain characters outside the BMP or a combining mark.
sharedWorksheet.getCell('D5').name = '𐐀A1';
sharedWorksheet.getCell('D6').name = 'éA1';
sharedWorksheet.fillFormula('F2:G3', 'SUM(𐐀A1,éA1,A1)', [1, 2, 3, 4]);

sharedWorksheet.insertRow(1, ['Title']);
sharedWorksheet.spliceColumns(1, 0, []);
const movedFollower: string | undefined = sharedWorksheet.getCell('C3').formula;
void movedFollower;

// Flat fillFormula example.
const flatFillWorksheet: Excel.Worksheet = workbook.addWorksheet('Flat fill');
flatFillWorksheet.getCell('A1').value = 1;
flatFillWorksheet.fillFormula('A2:A10', 'A1+1', [2, 3, 4, 5, 6, 7, 8, 9, 10]);

flatFillWorksheet.fillFormula('C3:B2', 'A1+1', [[1], []]);

// Callback fillFormula example.
const callbackWorksheet: Excel.Worksheet = workbook.addWorksheet('Callback fill');
callbackWorksheet.getCell('A1').value = 1;
callbackWorksheet.fillFormula('A2:A100', 'A1+1', (row, _col) => row);

callbackWorksheet.fillFormula('B2:B5', 'B1+1', (row, col) => {
  const previous = callbackWorksheet.getCell(row - 1, col).result;
  return typeof previous === 'number' ? previous + 1 : 1;
});

// Formula Type example.
const typeWorksheet: Excel.Worksheet = workbook.addWorksheet('Formula types');
const typedMaster: {
  formula: string;
  result: number;
  shareType: 'shared';
  ref: string;
} = { formula: 'A1+A2', result: 7, shareType: 'shared', ref: 'A3:B3' };
typeWorksheet.getCell('A3').value = typedMaster;
typeWorksheet.getCell('B3').value = { sharedFormula: 'A3', result: 7 };
const masterType: Excel.FormulaType | undefined = typeWorksheet.getCell('A3').formulaType;
const sharedType: Excel.FormulaType | undefined = typeWorksheet.getCell('B3').formulaType;
const noneType: Excel.FormulaType = Excel.FormulaType.None;
const expectedMasterType: Excel.FormulaType = Excel.FormulaType.Master;
const expectedSharedType: Excel.FormulaType = Excel.FormulaType.Shared;

// Array Formula master value with the documented range.
const arrayWorksheet: Excel.Worksheet = workbook.addWorksheet('Array formula');
const arrayMaster: {
  formula: string;
  result: number;
  shareType: 'array';
  ref: string;
} = {
  formula: 'A1',
  result: 10,
  shareType: 'array',
  ref: 'A2:B3',
};
arrayWorksheet.getCell('A2').value = arrayMaster;
arrayWorksheet.spliceColumns(1, 2);

const edits = workbook.addWorksheet('Grouped edits');
edits.fillFormula('C3:D4', 'A1+1', [2, 3, 4, 5]);
edits.spliceRows(3, 2, ['replacement'], []);
edits.fillFormula('C6:D6', 'A1+2', [3, 4]);
edits.getRow(6).splice(3, 2);
edits.fillFormula('C7:E7', 'A1+1', [2, 3, 4]);
edits.duplicateRow(7, 2, true);
const copiedExpression: string | undefined = edits.getCell('E9').formula;
void copiedExpression;

const sharedTail = workbook.addWorksheet('Shared tail');
sharedTail.fillFormula('C3:E4', 'A1+1', [2, 3, 4, 5, 6, 7]);
sharedTail.getCell('G3').value = { formula: 'E1+1', result: 10 };
sharedTail.getCell('I4').value = { sharedFormula: 'G3', result: 13 };
sharedTail.duplicateRow(4, 2, false);
const linkedExpression: string | undefined = sharedTail.getCell('I6').formula;
void linkedExpression;

const manualBook = new Excel.Workbook();
const manualSheet = manualBook.addWorksheet('Manual');
manualSheet.getCell('C3').value = { formula: 'A3+1', result: 0 };
manualSheet.getCell('E4').value = { sharedFormula: 'C3', result: false };
await manualBook.xlsx.writeBuffer();
const afterWrite = new Excel.Workbook();
afterWrite.model = structuredClone(manualBook.model);
afterWrite.getWorksheet('Manual')!.getCell('C5').value = { sharedFormula: 'C3', result: 7 };

// ExcelJS only declares three fillFormula arguments. The ExcelTS consumer
// in test/types.ts checks the fourth argument for array fills.
void [
  formula,
  result,
  translatedFormula,
  masterType,
  sharedType,
  noneType,
  expectedMasterType,
  expectedSharedType,
];
