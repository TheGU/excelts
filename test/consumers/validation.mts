import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Validation');

// Assign, read, replace, and remove names as shown in the Defined Names example.
const namedCell: Excel.Cell = worksheet.getCell('A1');
namedCell.name = 'PI';
const primaryName: string | undefined = namedCell.name;
namedCell.names = ['thing1', 'thing2'];
const assignedNames: string[] = namedCell.names;
namedCell.removeName('thing1');
const remainingNames: string[] = namedCell.names;

const selection = workbook.definedNames.getMatrix('Selection');
selection.addCell('Validation!A2:C5');
const plainRow: Excel.Address[] = [];
const decimalAddress: Excel.Address = {
  sheetName: 'Validation',
  row: '2',
  col: '4',
  address: 'D2',
  $col$row: '$D$2',
};
selection.findRowCell(plainRow, decimalAddress, true);
function inspectImport(row: unknown[], create: boolean) {
  selection.findRowCell(row, decimalAddress, false);
  selection.findRowCell(row, decimalAddress, create);
  selection.findRowCell(row, decimalAddress, true);
}
inspectImport([undefined, 0, false], true);
selection.findRowCell(['', 'item'], decimalAddress, false);
const position = {
  sheetName: worksheet.name,
  row: 2,
  col: 1,
  top: 2,
  left: 1,
  bottom: 2,
  right: 1,
};
const grid = selection.findSheet(position, false);
if (grid) {
  const sameGrid: typeof grid = grid.copyWithin(0, 0);
  sameGrid.copyWithin(2, 0, 1);
  const rows: string[] = Object.keys(grid);
  delete grid[3];
  grid.length = 5;
  const height: number = grid.length;
  const addresses: string[] = selection.map((cell) => cell.address);
  const last = grid.pop();
  if (Array.isArray(last)) Object.keys(last);
  const removedRows = grid.splice(-2);
  const removedSlots: number = removedRows.length;
  const extendedLength: number = grid.unshift();
  const firstSlot = grid.shift();
  void [extendedLength, firstSlot];
  const reversed: typeof grid = grid.reverse();
  void [rows, height, addresses, removedSlots, reversed];
}

// Literal list of valid values.
worksheet.getCell('A2').dataValidation = {
  type: 'list',
  allowBlank: true,
  formulae: ['"One,Two,Three,Four"'],
};

// List of valid values from a worksheet range.
worksheet.getCell('A3').dataValidation = {
  type: 'list',
  allowBlank: true,
  formulae: ['$D$5:$F$5'],
};

// Whole number that is not 5, with a custom error message.
worksheet.getCell('A4').dataValidation = {
  type: 'whole',
  operator: 'notEqual',
  showErrorMessage: true,
  formulae: [5],
  errorStyle: 'error',
  errorTitle: 'Five',
  error: 'The value must not be Five',
};

// Decimal number between 1.5 and 7, with an input prompt.
worksheet.getCell('A5').dataValidation = {
  type: 'decimal',
  operator: 'between',
  allowBlank: true,
  showInputMessage: true,
  formulae: [1.5, 7],
  promptTitle: 'Decimal',
  prompt: 'The value must between 1.5 and 7',
};

// Text shorter than 15 characters.
worksheet.getCell('A6').dataValidation = {
  type: 'textLength',
  operator: 'lessThan',
  showErrorMessage: true,
  allowBlank: true,
  formulae: [15],
};

// Date before 1 January 2016.
worksheet.getCell('A7').dataValidation = {
  type: 'date',
  operator: 'lessThan',
  showErrorMessage: true,
  allowBlank: true,
  formulae: [new Date(2016, 0, 1)],
};

const wholeRule: Excel.DataValidation | undefined = worksheet.getCell('A4').dataValidation;
const wholeFormula: number | string | Date | undefined =
  wholeRule?.type === 'whole' ? wholeRule.formulae[0] : undefined;
const dateRule: Excel.DataValidation | undefined = worksheet.getCell('A7').dataValidation;
const dateFormula: number | string | Date | undefined =
  dateRule?.type === 'date' ? dateRule.formulae[0] : undefined;

const customFlag: Excel.DataValidation = { type: 'custom', formulae: [false] };
worksheet.getCell('D12').dataValidation = customFlag;
worksheet.getCell('D13').dataValidation = { type: 'list', formulae: [true] };
customFlag.formulae[0] = true;
void [primaryName, assignedNames, remainingNames, wholeFormula, dateFormula];

const editable: Excel.DataValidation = {
  type: 'whole',
  operator: 'between',
  formulae: [1, 5],
  showInputMessage: true,
};
worksheet.getCell('B10').dataValidation = editable;
worksheet.getCell('C10').dataValidation = editable;
editable.prompt = 'Choose a value';
editable.formulae[1] = 9;
const current = worksheet.getCell('C10').dataValidation;
if (current?.formulae) current.formulae[0] = 2;

const validationCopy = new Excel.Workbook();
validationCopy.model = structuredClone(workbook.model);
const copiedValidation = validationCopy.getWorksheet('Validation')!.getCell('B10').dataValidation;
if (copiedValidation?.formulae) {
  copiedValidation.allowBlank = false;
  copiedValidation.formulae[1] = 20;
}

const validationBytes: Excel.Buffer = await validationCopy.xlsx.writeBuffer();
const reloaded = await new Excel.Workbook().xlsx.load(validationBytes);
const grouped = reloaded.getWorksheet('Validation')!.getCell('C10').dataValidation;
if (grouped?.formulae) grouped.formulae[1] = 30;
