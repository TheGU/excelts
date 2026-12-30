#!/usr/bin/env node
// Compare all documented time periods through both XLSX writers and readers.
// Usage: node test/compare-time-periods.mjs /tmp/excelts-reference [--reference]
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

// Period names follow the ExcelJS README list. Expected formulas come from
// ExcelJS output below so this remains independent of the implementation test.
const periods = [
  'lastWeek',
  'thisWeek',
  'nextWeek',
  'yesterday',
  'today',
  'tomorrow',
  'last7Days',
  'lastMonth',
  'thisMonth',
  'nextMonth',
];
const anchors = ['B2', 'F7'];
const override = 'B2>DATE(2024,1,1)';

async function write(Lib, streaming) {
  const book = streaming
    ? new Lib.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Lib.Workbook();
  const sheet = book.addWorksheet('Periods');
  for (const anchor of anchors) {
    sheet.addConditionalFormatting({
      ref: anchor,
      rules: periods.map((timePeriod) => ({
        type: 'timePeriod',
        timePeriod,
      })),
    });
  }
  sheet.addConditionalFormatting({
    ref: 'B2:B9',
    rules: [{ type: 'timePeriod', timePeriod: 'today', formulae: [override] }],
  });
  if (!streaming) return book.xlsx.writeBuffer();
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

function canonical(book) {
  return book.getWorksheet('Periods').conditionalFormattings.map(({ ref, rules }) => ({
    ref,
    rules: rules.map(({ type, timePeriod, formulae }) => ({ type, timePeriod, formulae })),
  }));
}

// The first transfer uses the ExcelJS document writer and reader.
let reference;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const observed = canonical(copy);
      if (!reference) {
        assert.equal(observed.length, anchors.length + 1);
        for (const [index, anchor] of anchors.entries()) {
          const group = observed[index];
          assert.equal(group.ref, anchor);
          assert.deepEqual(
            group.rules.map((rule) => rule.timePeriod),
            periods,
          );
          for (const rule of group.rules) {
            assert.equal(rule.type, 'timePeriod');
            assert.equal(rule.formulae.length, 1);
            assert.ok(rule.formulae[0].includes(anchor));
          }
        }
        assert.deepEqual(observed.at(-1).rules[0].formulae, [override]);
        reference = observed;
      }
      assert.deepEqual(observed, reference);
      // A second save must retain each concrete formula, including the override.
      const savedAgain = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        const final = canonical(await new SecondReader.Workbook().xlsx.load(savedAgain));
        assert.deepEqual(final, observed);
      }
    }
  }
}

console.log(
  `Verified ${periods.length} README periods across ${libraries.length ** 2 * 2} writer-reader cases and ${libraries.length ** 3 * 2} second saves`,
);
