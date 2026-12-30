import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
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
  assert.equal(sheet.dataValidations.find('A1048576').prompt, 'Try <this>');
  const restored = new Workbook();
  restored.model = model;
  assert.deepEqual(restored.getWorksheet().dataValidations.find('D6'), expected);
  const detached = restored.getWorksheet().dataValidations;
  assert.equal(detached.find('D6'), detached.find('A1048576'));
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().dataValidations.find('D6'), {
    ...expected,
    prompt: 'Try <this>',
  });
  assert.equal(copy.getWorksheet().dataValidations.find('A1048576').prompt, 'Try <this>');
  assert.equal(copy.getWorksheet().findRow(1048576), undefined);
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxValidationRanges: 1 } }), {
    code: 'LIMIT',
  });
  assert.equal(book.getWorksheet(), sheet);
});

test('imports keep rules with missing formulas like ExcelJS and skip rules without cells', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Keep');
  const valid =
    '<dataValidation type="custom" sqref="C3"><formula1>TRUE</formula1></dataValidation>';
  const rule = { type: 'custom', formulae: ['TRUE'] };
  for (const [xml, expected] of [
    [
      '<dataValidation sqref="A1"><formula1>5</formula1></dataValidation>',
      { type: 'any', formulae: ['5'] },
    ],
    ['<dataValidation type="any" sqref="A1"><extra/></dataValidation>', { type: 'any' }],
    ['<dataValidation type="any" sqref="A1" operator="between"/>', { type: 'any' }],
    ['<dataValidation sqref="A1">unexpected</dataValidation>', { type: 'any' }],
    ['<dataValidation type="whole" sqref="A1"/>', { type: 'whole' }],
    ['<dataValidation type="custom" sqref="A1"/>', { type: 'custom' }],
    ['<dataValidation type="any"/>'],
  ]) {
    const { dataValidations } = (
      await new Workbook().xlsx.load(await fixture(xml + valid))
    ).getWorksheet();
    assert.deepEqual(dataValidations.find('A1'), expected, xml);
    assert.deepEqual(dataValidations.find('C3'), rule);
  }
  const cell = original.getCell('A1');
  cell.dataValidation = { type: 'any', prompt: 'Help' };
  for (const invalid of [
    1,
    false,
    [],
    'bad',
    { type: 'any', formulae: { length: 0 } },
    { type: 'any', formulae: [1, 2, 3] },
    { type: 'any', operator: 'bogus' },
    { type: 'whole', formulae: [true] },
    { type: 'bogus' },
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
  input.formulae.push(NaN);
  assert.throws(() => book.model, /Invalid validation formula/);
  await assert.rejects(book.xlsx.writeBuffer(), /Invalid validation formula/);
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

test('one validation record links areas until rewritten as separate records', async () => {
  const record = (refs) =>
    `<dataValidation type="whole" sqref="${refs}" prompt="Original"><formula1>1</formula1><formula2>10</formula2></dataValidation>`;
  const bytes = await fixture(record('A1:A3  C2:D4 F1') + record('H1'));
  const book = await new Workbook().xlsx.load(bytes);
  const sheet = book.getWorksheet();
  const rules = sheet.dataValidations;
  const shared = rules.find('A1');
  assert.equal(shared, rules.find('D4'));
  assert.equal(shared, rules.find('F1'));
  assert.notEqual(shared, rules.find('H1'));
  sheet.getCell('C3').dataValidation = { type: 'any' };
  shared.formulae[1] = 20;
  shared.prompt = 'Changed';
  for (const key of ['A3', 'C2', 'D3', 'D4', 'F1']) assert.equal(rules.find(key), shared);
  assert.equal(rules.find('C3').type, 'any');
  assert.equal(rules.find('H1').formulae[1], 10);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const saved = copy.getWorksheet().dataValidations;
  assert.deepEqual(saved.find('A3'), shared);
  assert.deepEqual(saved.find('F1'), shared);
  saved.find('A1').formulae[1] = 30;
  assert.equal(saved.find('A3').formulae[1], 30);
  assert.equal(saved.find('F1').formulae[1], 20);
  assert.equal(saved.find('D4').formulae[1], 20);
  assert.equal(saved.find('H1').prompt, 'Original');
});

test('one date rule shares its editable cutoff only within its XML record', async () => {
  const record = (refs) =>
    `<dataValidation type="date" operator="equal" sqref="${refs}"><formula1>43831</formula1></dataValidation>`;
  const book = await new Workbook().xlsx.load(await fixture(record('A1 C2:C5') + record('E1')));
  const rules = book.getWorksheet().dataValidations;
  rules.find('C3').formulae[0].setUTCFullYear(2025);
  assert.equal(rules.find('A1').formulae[0].getUTCFullYear(), 2025);
  assert.equal(rules.find('E1').formulae[0].getUTCFullYear(), 2020);
});

test('a later overlapping area wins and the rest of the earlier rule stays', async () => {
  const whole = (refs, value) =>
    `<dataValidation type="whole" operator="equal" sqref="${refs}"><formula1>${value}</formula1></dataValidation>`;
  const load = async (records) =>
    (await new Workbook().xlsx.load(await fixture(records))).getWorksheet();
  const values = (sheet, cells) =>
    cells.map((cell) => sheet.getCell(cell).dataValidation?.formulae[0]);
  const partial = await load(whole('A1:A3', 1) + whole('A3:A6', 5));
  assert.deepEqual(values(partial, ['A1', 'A2', 'A3', 'A6', 'A7']), [1, 1, 5, 5, undefined]);
  assert.deepEqual(Object.keys(partial.dataValidations.model), ['A1:A2', 'A3:A6']);
  const covering = await load(whole('A1', 1) + whole('A1:A1000', 5));
  assert.deepEqual(Object.keys(covering.dataValidations.model), ['A1:A1000']);
  const inside = await load(whole('A1:C3', 1) + whole('A1:A2 B2', 5));
  assert.deepEqual(values(inside, ['A1', 'A3', 'B2', 'C3']), [5, 1, 5, 1]);
  const repeated = await load('<dataValidation sqref="A1:B2 B2:C3"/>');
  assert.deepEqual(repeated.getCell('A1').dataValidation, { type: 'any' });
  assert.deepEqual(repeated.getCell('C3').dataValidation, { type: 'any' });
  const copy = new Workbook();
  copy.model = partial.workbook.model;
  assert.deepEqual(values(copy.getWorksheet(), ['A2', 'A3']), [1, 5]);
});

test('pieces left by overlapping areas count toward the validation limit', async () => {
  // Each cell inside the first rectangle leaves up to four pieces of it.
  const refs = Array.from({ length: 10 }, (_, i) => `B${2 * i + 2}`);
  const bytes = await fixture(`<dataValidation sqref="A1:C100 ${refs.join(' ')}"/>`);
  await new Workbook().xlsx.load(bytes, { limits: { maxValidationRanges: 100 } });
  await assert.rejects(new Workbook().xlsx.load(bytes, { limits: { maxValidationRanges: 12 } }), {
    code: 'LIMIT',
    limit: 'maxValidationRanges',
  });
});

test('excess validation areas fail before replacing live state', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Keep');
  const bytes = await fixture('<dataValidation sqref="A1:A1048576 C1:C1048576 E1"/>');
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxValidationRanges: 2 } }), {
    code: 'LIMIT',
    limit: 'maxValidationRanges',
  });
  assert.equal(book.getWorksheet(), original);
});

test('ExcelJS rules with missing or extra formulae write and reload', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rules = [
    { type: 'decimal', allowBlank: true, prompt: 'Value' },
    { type: 'list', formulae: [] },
    { type: 'whole', operator: 'between', formulae: [1] },
    { type: 'whole', operator: 'equal', formulae: [1, 2] },
    { type: 'any', formulae: ['5'] },
  ];
  rules.forEach((rule, i) => {
    sheet.getCell(i + 1, 1).dataValidation = rule;
  });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    rules.map((_, i) => copy.getWorksheet().getCell(i + 1, 1).dataValidation),
    [
      { type: 'decimal', allowBlank: true, prompt: 'Value' },
      // A list always has the array that its type declares.
      { type: 'list', formulae: [] },
      rules[2],
      rules[3],
      rules[4],
    ],
  );
});
