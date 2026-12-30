// Compare the Cell helpers separately from CSV file serialization.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import ExcelTS, { ValueType as V, FormulaType } from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const date = new Date('2024-01-02T03:04:05Z');
const rich = { richText: [{ text: 'A&' }, { text: '"B"' }] };
const link = { text: 'Label<', hyperlink: 'https://example.org/x?a=1&b=2' };
const error = { error: '#N/A' };
const direct = [
  [undefined, V.Null, '', ''],
  [null, V.Null, '', ''],
  [0, V.Number, '0', '0'],
  [-5.75, V.Number, '-5.75', '-5.75'],
  ['', V.String, '', '""'],
  ['A&"B"<\'>', V.String, 'A&"B"<\'>', '"A&""B""<\'>"'],
  [false, V.Boolean, 'false', '0'],
  [true, V.Boolean, 'true', '1'],
  [date, V.Date, String(date), date.toISOString()],
  [error, V.Error, error.error, error.error],
  [rich, V.RichText, 'A&"B"', '"A&""B"""'],
  [link, V.Hyperlink, link.text, link.hyperlink],
];
const cached = [
  [undefined, V.Null, ''],
  [0, V.Number, '0'],
  [12, V.Number, '12'],
  [false, V.Boolean, 'false'],
  [true, V.Boolean, 'true'],
  ['', V.String, ''],
  ['A&"B"', V.String, 'A&"B"'],
  [date, V.Date, String(date)],
  [error, V.Error, error.error],
];

function build(lib) {
  const book = new lib.Workbook(),
    sheet = book.addWorksheet('Values');
  for (const [i, [value]] of direct.entries()) {
    const cell = sheet.getCell(i + 1, 1);
    cell.value = 'replace';
    cell.value = structuredClone(value);
    if (value === date) cell.numFmt = 'yyyy-mm-dd hh:mm:ss';
    sheet.mergeCells(i + 1, 1, i + 1, 2);
  }
  for (const [i, [result]] of cached.entries()) {
    const cell = sheet.getCell(i + 1, 3);
    cell.value =
      result === undefined ? { formula: 'A1' } : { formula: 'A1', result: structuredClone(result) };
    if (result === date) cell.numFmt = 'yyyy-mm-dd hh:mm:ss';
    sheet.mergeCells(i + 1, 3, i + 1, 4);
  }
  sheet.fillFormula('E1:E4', 'A1', [0, false, 12, 'text']);
  return book;
}
function checkText(cell, text) {
  if (text === null) {
    for (const read of [() => cell.text, () => cell.html, () => cell.toString()])
      assert.throws(read, TypeError);
    return;
  }
  const entities = { '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&apos;', '"': '&quot;' };
  assert.equal(cell.text, text, cell.address);
  assert.equal(cell.toString(), text, cell.address);
  assert.equal(
    cell.html,
    text.replace(/[&<>"']/g, (c) => entities[c]),
    cell.address,
  );
}
function merged(cell, type, text) {
  assert.equal(cell.type, V.Merge);
  assert.equal(cell.effectiveType, type);
  assert.equal(cell.toCsvString(), '');
  checkText(cell, text);
}
function check(book, reference, reloaded) {
  const sheet = book.getWorksheet();
  for (const [i, [value, type, text, csv]] of direct.entries()) {
    const cell = sheet.getCell(i + 1, 1);
    assert.equal(cell.type, type, cell.address);
    assert.equal(cell.effectiveType, type);
    if (type === V.Null) assert.equal(cell.value, null);
    assert.equal(cell.isHyperlink, type === V.Hyperlink);
    checkText(cell, text);
    if (reference && type === V.RichText) assert.throws(() => cell.toCsvString(), TypeError);
    else
      assert.equal(
        cell.toCsvString(),
        reference && type === V.Boolean ? Number(csv) : csv,
        cell.address,
      );
    let follower = text;
    if (reference && type === V.Null) follower = null;
    else if (reference && [V.Error, V.RichText, V.Hyperlink].includes(type))
      follower = '[object Object]';
    merged(sheet.getCell(i + 1, 2), type, follower);
  }
  function formula(cell, result, type, text) {
    const expected =
      reference && ([V.Boolean, V.Error].includes(type) || (reloaded && result === ''))
        ? V.Null
        : type;
    const shown = reference ? (result ? String(result) : '') : text;
    assert.equal(cell.type, V.Formula);
    assert.equal(cell.effectiveType, expected, cell.address);
    assert.equal(cell.toCsvString(), shown, cell.address);
    checkText(cell, shown);
    return expected;
  }
  for (const [i, [result, type, text]] of cached.entries()) {
    const cell = sheet.getCell(i + 1, 3);
    assert.equal(cell.formulaType, FormulaType.Master);
    const effective = formula(cell, result, type, text);
    merged(sheet.getCell(i + 1, 4), effective, reference ? '[object Object]' : text);
  }
  for (const [i, result] of [0, false, 12, 'text'].entries()) {
    const cell = sheet.getCell(i + 1, 5);
    assert.equal(cell.formulaType, i === 0 ? FormulaType.Master : FormulaType.Shared);
    formula(cell, result, [V.Number, V.Boolean, V.Number, V.String][i], String(result));
  }
}
for (const [source, reader] of [
  [ExcelJS, ExcelTS],
  [ExcelTS, ExcelJS],
]) {
  const book = build(source);
  check(book, source === ExcelJS, false);
  check(
    await new reader.Workbook().xlsx.load(await book.xlsx.writeBuffer()),
    reader === ExcelJS,
    true,
  );
}
console.log('Cell helpers verified on 46 cells before and after both ExcelJS transfers');
