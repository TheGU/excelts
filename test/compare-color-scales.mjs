#!/usr/bin/env node
// Compare README color scales across document and streaming XLSX transfers.
// Usage: node test/compare-color-scales.mjs /tmp/excelts-reference [--reference]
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

const colors = [
  { argb: 'FFFF0000' },
  { theme: 4, tint: 0.25 },
  { argb: 'FFFFFF00' },
  { theme: 5, tint: -0.2 },
  { argb: 'FF00B050' },
];
const formula = 'MAX(A1:A8)';
const groups = [
  [
    { type: 'num', value: 0 },
    { type: 'percentile', value: 100 },
  ],
  [
    { type: 'percent', value: 0 },
    { type: 'percentile', value: 50 },
    { type: 'percent', value: 100 },
  ],
  [
    { type: 'num', value: -5 },
    { type: 'percentile', value: 25 },
    { type: 'percentile', value: 75 },
    { type: 'num', value: 5 },
  ],
  [
    { type: 'num', value: 0 },
    { type: 'percent', value: 25 },
    { type: 'percentile', value: 50 },
    { type: 'percent', value: 75 },
    { type: 'num', value: 100 },
  ],
  [
    { type: 'num', value: 0 },
    { type: 'formula', value: formula },
  ],
].map((cfvo, index) => {
  const col = 'ABCDE'[index];
  return {
    ref: `${col}1:${col}8`,
    rules: [{ type: 'colorScale', cfvo, color: colors.slice(0, cfvo.length) }],
  };
});

async function write(Lib, streaming) {
  const book = streaming
    ? new Lib.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Lib.Workbook();
  const sheet = book.addWorksheet('Scales');
  for (const group of groups) sheet.addConditionalFormatting(structuredClone(group));
  if (!streaming) return book.xlsx.writeBuffer();
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

function check(book, formulaValue) {
  const actual = book.getWorksheet('Scales').conditionalFormattings;
  assert.equal(actual.length, groups.length);
  for (const [i, group] of groups.entries()) {
    assert.equal(actual[i].ref, group.ref);
    assert.equal(actual[i].rules.length, 1);
    const rule = actual[i].rules[0];
    assert.equal(rule.type, 'colorScale');
    assert.deepEqual(rule.color, group.rules[0].color);
    // ExcelJS parses formula stops as numbers, then writes the resulting NaN
    // back as text. Once that happens neither reader can recover the formula.
    const expected = group.rules[0].cfvo.map((stop) =>
      stop.type === 'formula' ? { type: 'formula', value: formulaValue } : stop,
    );
    assert.deepEqual(rule.cfvo, expected);
  }
}

let transfers = 0,
  secondSaves = 0;
for (const Writer of libraries)
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const formulaValue = Reader === ExcelJS ? NaN : formula;
      check(copy, formulaValue);
      transfers++;
      const again = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        const secondFormulaValue =
          SecondReader === ExcelJS ? NaN : Reader === ExcelJS ? 'NaN' : formula;
        check(await new SecondReader.Workbook().xlsx.load(again), secondFormulaValue);
        secondSaves++;
      }
    }
  }

console.log(
  `Verified color scales with 2–5 stops, ${transfers} transfers and ${secondSaves} second reads`,
);
