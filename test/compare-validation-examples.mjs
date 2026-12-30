// ExcelJS 4.4.0 README, Defined Names and Data Validations.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from '@thegu/excelts';
import { validationExamples } from './validation-examples.mjs';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];
const operators = [
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
];
function examples() {
  return [
    ...validationExamples(),
    { type: 'custom', formulae: ['COUNTIF($D$5:$F$5,A7)=1'] },
    ...operators.map((operator) => ({
      type: 'whole',
      operator,
      formulae: operator === 'between' || operator === 'notBetween' ? [1, 10] : [5],
    })),
  ];
}

function populate(sheet) {
  const cell = sheet.getCell('A1');
  cell.name = 'PI';
  assert.equal(cell.name, 'PI');
  cell.names = ['thing1', 'thing2'];
  assert.deepEqual(cell.names, ['thing1', 'thing2']);
  cell.removeName('thing1');
  assert.deepEqual(cell.names, ['thing2']);
  examples().forEach((rule, i) => {
    sheet.getCell(i + 1, 1).dataValidation = rule;
  });
}

function check(sheet, exported) {
  assert.deepEqual(sheet.getCell('A1').names, ['thing2']);
  for (const [i, rule] of examples().entries()) {
    if (exported && rule.errorStyle === 'error') rule.errorStyle = 'stop';
    assert.deepEqual(sheet.getCell(i + 1, 1).dataValidation, rule, 'A' + (i + 1));
  }
}

for (const writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new writer.stream.xlsx.WorkbookWriter() : new writer.Workbook();
    const sheet = book.addWorksheet('Rules');
    populate(sheet);
    check(sheet, false);
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const reader of libraries) {
      const copy = await new reader.Workbook().xlsx.load(bytes);
      check(copy.getWorksheet('Rules'), writer === ExcelTS);
      if (reader === ExcelTS && writer === ExcelJS) {
        const saved = await new ExcelJS.Workbook().xlsx.load(await copy.xlsx.writeBuffer());
        check(saved.getWorksheet('Rules'), true);
        check(copy.getWorksheet('Rules'), false);
      }
    }
  }
}
console.log(
  'Checked cell names, six rules, custom formulas and all eight operators across both writing modes',
);
