import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

const list = {
  type: 'list',
  formulae: ['"Yes,No"'],
  allowBlank: true,
  showErrorMessage: true,
  errorStyle: 'stop',
  errorTitle: 'Choose',
  error: 'Yes & No',
  showInputMessage: true,
  promptTitle: 'Help',
  prompt: 'Select <one>',
};
test('rules on blank cells round-trip with prompts, formulae, dates and both date systems', async () => {
  for (const date1904 of [true, false]) {
    const book = new Workbook();
    book.properties.date1904 = date1904;
    const sheet = book.addWorksheet();
    const rules = [
      list,
      { type: 'custom', formulae: ['LEN(B1)>0'] },
      { type: 'whole', operator: 'between', formulae: [1, 5] },
      { type: 'decimal', operator: 'greaterThan', formulae: [1.25] },
      { type: 'date', operator: 'lessThan', formulae: [new Date('2024-05-01Z')] },
      { type: 'textLength', operator: 'lessThanOrEqual', formulae: [40] },
    ];
    rules.forEach((rule, i) => {
      sheet.getCell(1, i + 1).dataValidation = rule;
    });
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(copy.actualRowCount, 0);
    rules.forEach((rule, i) => assert.deepEqual(copy.getCell(1, i + 1).dataValidation, rule));
  }
});

test('range validation stays sparse and supports exceptions without overwriting neighbors', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.dataValidations.add('A1:C1048576', list);
  sheet.getCell('B3').dataValidation = { type: 'custom', formulae: ['B3<5'] };
  sheet.getCell('B4').dataValidation = undefined;
  assert.equal(sheet.findRow(1000), undefined);
  const bytes = await book.xlsx.writeBuffer();
  const copy = (await new Workbook().xlsx.load(bytes, { limits: { maxCells: 1 } })).getWorksheet();
  // Accessing B3 and B4 created blank handles. Their rows survive the
  // first save, but the range itself never allocates cells or fills gaps.
  assert.equal(copy.rowCount, 4);
  assert.equal(copy.actualRowCount, 0);
  assert.deepEqual(
    copy.allocatedRows().map((row) => [row.number, row.cellCount]),
    [
      [3, 0],
      [4, 0],
    ],
  );
  assert.equal(copy.findRow(1000), undefined);
  assert.deepEqual(copy.getCell('A3').dataValidation, list);
  assert.equal(copy.getCell('B3').dataValidation.type, 'custom');
  assert.equal(copy.getCell('B4').dataValidation, undefined);
  assert.deepEqual(copy.getCell('C1048576').dataValidation, list);
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxValidationRanges: 1 } }), {
    code: 'LIMIT',
    limit: 'maxValidationRanges',
  });
  assert.equal(book.getWorksheet(), sheet);
});

test('invalid rule replacement leaves the existing rule intact and dates are isolated', () => {
  const cell = new Workbook().addWorksheet().getCell('C3');
  const date = new Date('2024-01-01Z');
  cell.dataValidation = { type: 'date', operator: 'equal', formulae: [date] };
  date.setTime(0);
  cell.dataValidation.formulae[0].setTime(0);
  for (const rule of [
    { type: 'other', formulae: ['1'] },
    { type: 'whole', operator: 'between', formulae: [1] },
    { type: 'date', operator: 'equal', formulae: [new Date(NaN)] },
    { type: 'list', formulae: [] },
  ]) {
    assert.throws(() => {
      cell.dataValidation = rule;
    });
  }
  assert.equal(cell.dataValidation.formulae[0].getUTCFullYear(), 2024);
});

test('the README error alert exports as stop without changing the assigned rule', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Alerts');
  const styles = ['error', 'stop', 'warning', 'information', undefined];
  const rules = styles.map((errorStyle) => ({
    type: 'whole',
    operator: 'notEqual',
    showErrorMessage: true,
    formulae: [5],
    errorTitle: 'Five',
    error: 'The value must not be Five',
    ...(errorStyle && { errorStyle }),
  }));
  rules.forEach((rule, i) => {
    sheet.getCell(1, i + 1).dataValidation = rule;
  });
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  rules.forEach((rule, i) => {
    assert.deepEqual(sheet.getCell(1, i + 1).dataValidation, rule);
    assert.deepEqual(
      copy.getCell(1, i + 1).dataValidation,
      i ? rule : { ...rule, errorStyle: 'stop' },
    );
  });
});
