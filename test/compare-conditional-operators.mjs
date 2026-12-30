#!/usr/bin/env node
// Compare documented conditional operators across document and streaming XLSX transfers.
// Usage: node test/compare-conditional-operators.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const comparisons = [
  ['equal', [4]],
  ['notEqual', [4]],
  ['greaterThan', [4]],
  ['greaterThanOrEqual', [4]],
  ['lessThan', [4]],
  ['lessThanOrEqual', [4]],
  ['between', [2, 6]],
  ['notBetween', [2, 6]],
];
const textFormulas = {
  containsText: 'NOT(ISERROR(SEARCH("alpha",C2)))',
  containsBlanks: 'LEN(TRIM(C2))=0',
  notContainsBlanks: 'LEN(TRIM(C2))>0',
  containsErrors: 'ISERROR(C2)',
  notContainsErrors: 'NOT(ISERROR(C2))',
};
const groups = [
  ...comparisons.map(([operator, formulae]) => ({
    ref: 'B2:B8',
    rules: [{ type: 'cellIs', operator, formulae }],
  })),
  ...Object.keys(textFormulas).map((operator) => ({
    ref: 'C2:C8',
    rules: [
      { type: 'containsText', operator, ...(operator === 'containsText' && { text: 'alpha' }) },
    ],
  })),
  {
    ref: 'D2:D8',
    rules: [
      { type: 'top10' },
      { type: 'top10', rank: 3, bottom: true },
      { type: 'top10', rank: 25, percent: true },
      { type: 'top10', rank: 20, percent: true, bottom: true },
    ],
  },
  {
    ref: 'E2:E8',
    rules: [
      { type: 'aboveAverage' },
      { type: 'aboveAverage', aboveAverage: false },
      { type: 'aboveAverage', aboveAverage: true },
    ],
  },
];

// Check the observable defaults in addition to the effective criteria. Only
// ExcelTS writes the search text attribute and only ExcelTS reads it.
function check(book, writer, reader, hasText) {
  const actual = book.getWorksheet('Rules').conditionalFormattings;
  assert.deepEqual(
    actual.map((g) => g.ref),
    groups.map((g) => g.ref),
  );
  let priority = 0;
  actual.forEach(({ rules }, index) => {
    const expected = groups[index].rules;
    assert.equal(rules.length, expected.length);
    rules.forEach((rule, i) => {
      const input = expected[i];
      assert.equal(rule.type, input.type);
      assert.equal(rule.priority, ++priority);
      assert.equal(rule.operator, input.operator);
      switch (input.type) {
        case 'cellIs':
          assert.deepEqual(rule.formulae, input.formulae.map(String));
          break;
        case 'containsText':
          assert.deepEqual(rule.formulae, [textFormulas[input.operator]]);
          assert.equal(rule.text, hasText ? input.text : undefined);
          break;
        case 'top10':
          assert.equal(rule.rank, input.rank ?? 10);
          for (const key of ['percent', 'bottom'])
            assert.equal(rule[key], input[key] ?? (reader === ExcelJS ? undefined : false));
          break;
        case 'aboveAverage':
          assert.equal(
            rule.aboveAverage,
            input.aboveAverage === false
              ? false
              : writer === ExcelJS && reader === ExcelJS
                ? undefined
                : true,
          );
          break;
      }
    });
  });
}

async function write(Lib, streaming) {
  const book = streaming
    ? new Lib.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Lib.Workbook();
  const sheet = book.addWorksheet('Rules');
  sheet.addRow(['Row', 'Comparison', 'Text', 'Rank', 'Average']);
  for (let row = 2; row <= 8; row++)
    sheet.addRow([row, row - 5, row === 4 ? '' : `alpha ${row}`, row * 10, row]);
  const live = streaming ? sheet.conditionalFormatting : sheet.conditionalFormattings;
  for (const group of groups) {
    const source = structuredClone(group);
    sheet.addConditionalFormatting(source);
    assert.equal(live.at(-1), source);
    assert.deepEqual(source, group);
  }
  if (streaming) {
    sheet.commit();
    await book.commit();
    return book.stream.read();
  }
  return book.xlsx.writeBuffer();
}

let transfers = 0,
  secondSaves = 0;
for (const Writer of libraries)
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const hasText = Writer === ExcelTS && Reader === ExcelTS;
      check(copy, Writer, Reader, hasText);
      transfers++;
      // Second saves use the document writer, as both readers expose the loaded model there.
      const again = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        const finalBook = await new SecondReader.Workbook().xlsx.load(again);
        check(finalBook, Reader, SecondReader, hasText && SecondReader === ExcelTS);
        secondSaves++;
      }
    }
  }

console.log(
  `Verified 20 conditional rules, ${transfers} transfers and ${secondSaves} second reads`,
);
