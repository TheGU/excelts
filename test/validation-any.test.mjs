import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const path = 'xl/worksheets/sheet1.xml';
async function fixture(records) {
  const book = new Workbook();
  book.addWorksheet('Input').getCell('B2').value = 42;
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(parts[path]);
  parts[path] = strToU8(
    xml.replace('</worksheet>', '<dataValidations>' + records + '</dataValidations></worksheet>'),
  );
  return zipSync(parts);
}

test('empty validation left by ExcelJS removal survives a second save beside a whole-number rule', async () => {
  const input = await fixture(
    '<dataValidation type="whole" sqref="A1"><formula1>1</formula1><formula2>5</formula2></dataValidation><dataValidation sqref="C2"/>',
  );
  const book = await new Workbook().xlsx.load(input);
  assert.deepEqual(book.getWorksheet().getCell('C2').dataValidation, { type: 'any' });
  const saved = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(saved)[path]);
  assert.match(xml, /<dataValidation sqref="C2"\/>/);
  const copy = await new Workbook().xlsx.load(saved);
  assert.deepEqual(copy.getWorksheet().getCell('C2').dataValidation, { type: 'any' });
  assert.deepEqual(copy.getWorksheet().getCell('A1').dataValidation.formulae, [1, 5]);
  const skipped = await new Workbook().xlsx.load(input, { ignoreNodes: ['dataValidations'] });
  assert.equal(skipped.getWorksheet().getCell('C2').dataValidation, undefined);
});

test('prompt-only validation supports disjoint sparse ranges, model copies and edited messages', async () => {
  const bytes = await fixture(
    '<dataValidation type="any" sqref="A1:A1048576 C2:D6" showInputMessage="1" promptTitle="Help" prompt="A &amp; B"/>',
  );
  const book = await new Workbook().xlsx.load(bytes, { limits: { maxCells: 1 } });
  const sheet = book.getWorksheet();
  const expected = { type: 'any', showInputMessage: true, promptTitle: 'Help', prompt: 'A & B' };
  assert.deepEqual(sheet.dataValidations.find('A1048576'), expected);
  assert.equal(sheet.findRow(1048576), undefined);
  const model = book.model;
  sheet.getCell('C3').dataValidation.prompt = 'Try <this>';
  const restored = new Workbook();
  restored.model = model;
  assert.deepEqual(restored.getWorksheet().dataValidations.find('D6'), expected);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().dataValidations.find('D6'), {
    ...expected,
    prompt: 'Try <this>',
  });
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxValidationRanges: 1 } }), {
    code: 'LIMIT',
  });
  assert.equal(book.getWorksheet(), sheet);
});

test('absent type does not excuse unexpected formulas, children or malformed rules', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Keep');
  for (const invalid of [
    '<dataValidation sqref="A1"><formula1>5</formula1></dataValidation>',
    '<dataValidation type="any" sqref="A1"><extra/></dataValidation>',
    '<dataValidation type="whole" sqref="A1"/>',
    '<dataValidation type="custom" sqref="A1"/>',
    '<dataValidation type="any" sqref="A1" operator="between"/>',
    '<dataValidation sqref="A1" showInputMessage="bad"/>',
    '<dataValidation type="any"/>',
    '<dataValidation sqref="A1">unexpected</dataValidation>',
  ]) {
    await assert.rejects(book.xlsx.load(await fixture(invalid)), { name: 'XlsxReadError' });
    assert.equal(book.getWorksheet(), original);
  }
  const cell = original.getCell('A1');
  cell.dataValidation = { type: 'any', prompt: 'Help' };
  for (const invalid of [
    1,
    false,
    [],
    'bad',
    { type: 'any', formulae: [5] },
    { type: 'any', formulae: { length: 0 } },
    { type: 'any', formulae: [], operator: 'between' },
    { type: 'whole', formulae: [] },
    { type: 'any', operator: 'equal' },
    { type: 'list' },
  ]) {
    assert.throws(() => {
      cell.dataValidation = invalid;
    });
    assert.equal(cell.dataValidation.prompt, 'Help');
  }
});

test('empty formula arrays preserve live prompts and snapshots but disappear after XLSX reload', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Hints');
  const input = { type: 'any', formulae: [], prompt: 'Before' };
  sheet.getCell('D2').dataValidation = input;
  assert.equal(sheet.dataValidations.find('D2'), input);
  const frozen = Object.freeze({ prompt: 'Implicit', formulae: Object.freeze([]) });
  const added = sheet.dataValidations.add('E2', frozen);
  assert.deepEqual(added, { type: 'any', prompt: 'Implicit', formulae: [] });
  assert.notEqual(added.formulae, frozen.formulae);
  const model = book.model;
  input.prompt = 'After';
  input.formulae.push('invalid');
  assert.throws(() => book.model, /Unrestricted validation/);
  await assert.rejects(book.xlsx.writeBuffer(), /Unrestricted validation/);
  input.formulae.pop();
  const restored = new Workbook();
  restored.model = model;
  const captured = restored.getWorksheet().getCell('D2').dataValidation;
  assert.deepEqual(captured, { type: 'any', formulae: [], prompt: 'Before' });
  assert.notEqual(captured.formulae, input.formulae);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().getCell('D2').dataValidation, {
    type: 'any',
    prompt: 'After',
  });
  assert.deepEqual(copy.getWorksheet().getCell('E2').dataValidation, {
    type: 'any',
    prompt: 'Implicit',
  });
});
