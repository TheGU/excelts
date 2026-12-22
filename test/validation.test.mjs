import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from 'excelts';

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

test('invalid rule replacement preserves the live date and model snapshots isolate it', () => {
  const cell = new Workbook().addWorksheet().getCell('C3');
  const date = new Date('2024-01-01Z');
  cell.dataValidation = { type: 'date', operator: 'equal', formulae: [date] };
  const captured = cell.worksheet.model.dataValidations.C3;
  date.setUTCFullYear(2025);
  assert.equal(cell.dataValidation.formulae[0], date);
  assert.equal(captured.formulae[0].getUTCFullYear(), 2024);
  captured.formulae[0].setTime(0);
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
  assert.equal(cell.dataValidation.formulae[0].getUTCFullYear(), 2025);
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

test('shared validation edits survive both saves while model snapshots detach', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Rules');
  const rule = { type: 'whole', operator: 'between', formulae: [1, 5], prompt: 'Original' };
  const cell = sheet.getCell('A1');
  cell.dataValidation = rule;
  assert.equal(sheet.dataValidations.add('C2', rule), rule);
  assert.equal(sheet.dataValidations.find('A1'), rule);
  assert.equal(sheet.dataValidations.model.A1, rule);
  assert.equal(cell.dataValidation, rule);
  const snapshot = sheet.model;
  cell.dataValidation.formulae[1] = 9;
  sheet.dataValidations.model.C2.prompt = 'Edited';
  assert.deepEqual(snapshot.dataValidations.A1.formulae, [1, 5]);
  assert.equal(snapshot.dataValidations.C2.prompt, 'Original');
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const imported = saved.getWorksheet().getCell('A1');
  assert.deepEqual(imported.dataValidation, rule);
  assert.deepEqual(saved.getWorksheet().getCell('C2').dataValidation, rule);
  imported.dataValidation.formulae[0] = 3;
  const copy = await new Workbook().xlsx.load(await saved.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().getCell('A1').dataValidation.formulae, [3, 9]);
});

test('invalid live validation edits block capture and export until repaired', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Edit');
  const rule = { type: 'whole', operator: 'between', formulae: [1, 5] };
  sheet.getCell('C3').dataValidation = rule;
  rule.formulae.pop();
  assert.throws(() => sheet.model, /formula count/);
  await assert.rejects(book.xlsx.writeBuffer(), /formula count/);
  rule.formulae.push(6);
  rule.showInputMessage = 1;
  assert.throws(() => book.model, /validation flag/);
  rule.showInputMessage = true;
  const result = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(result.getWorksheet().getCell('C3').dataValidation, rule);
});

test('editing a range rule stays sparse after a cell replacement', () => {
  const sheet = new Workbook().addWorksheet();
  const rule = { ...list, formulae: [...list.formulae] };
  sheet.dataValidations.add('A1:C1048576', rule);
  sheet.getCell('B3').dataValidation = { type: 'custom', formulae: ['B3<5'] };
  sheet.getCell('A1').dataValidation.prompt = 'Updated';
  assert.equal(sheet.dataValidations.find('C1048576').prompt, 'Updated');
  assert.equal(sheet.dataValidations.find('B3').prompt, undefined);
  assert.equal(sheet.findRow(1048576), undefined);
});

test('a frozen input produces an editable validation without changing the template', () => {
  const template = Object.freeze({
    type: 'whole',
    operator: 'between',
    formulae: Object.freeze([1, 5]),
  });
  const sheet = new Workbook().addWorksheet();
  const rule = sheet.dataValidations.add('A1', template);
  rule.formulae[1] = 10;
  rule.prompt = 'New value';
  assert.deepEqual(sheet.getCell('A1').dataValidation.formulae, [1, 10]);
  assert.deepEqual(template.formulae, [1, 5]);
  assert.equal(template.prompt, undefined);
});

test('streaming commit validates live edits and captures dates once', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Dates');
  const cutoff = new Date('2024-01-01Z');
  sheet.getCell('B2').dataValidation = { type: 'date', operator: 'lessThan', formulae: [cutoff] };
  cutoff.setUTCFullYear(2025);
  sheet.commit();
  cutoff.setUTCFullYear(2026);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet().getCell('B2').dataValidation.formulae[0].getUTCFullYear(), 2025);
  const invalid = new stream.xlsx.WorkbookWriter();
  const badSheet = invalid.addWorksheet('Invalid');
  const rule = badSheet.dataValidations.add('A1', { type: 'list', formulae: ['"a,b"'] });
  rule.formulae.length = 0;
  assert.throws(() => badSheet.commit(), /formula count/);
  assert.equal(badSheet.committed, false);
  await assert.rejects(invalid.commit(), /formula count/);
});
