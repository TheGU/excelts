#!/usr/bin/env node
// Usage: node test/compare-conditional-model.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = process.argv.includes('--reference')
  ? null
  : (await import('@thegu/excelts')).default;
const libs = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

function setup(Library) {
  const book = new Library.Workbook();
  const one = book.addWorksheet('One');
  const two = book.addWorksheet('Two');
  const rule = { type: 'expression', formulae: ['A1>0'], style: { font: { bold: true } } };
  one.addConditionalFormatting({ ref: 'A1', rules: [rule] });
  two.addConditionalFormatting({ ref: 'C1', rules: [rule] });
  two.addConditionalFormatting({ ref: 'D1', rules: [{ ...rule }] });
  two.addConditionalFormatting({ ref: 'E1', rules: [structuredClone(rule)] });
  return book;
}

const getRules = (book) =>
  ['One!A1', 'Two!C1', 'Two!D1', 'Two!E1'].map((key) => {
    const [tab, address] = key.split('!');
    const sheet = book.getWorksheet(tab);
    return sheet.conditionalFormattings.find((entry) => entry.ref === address).rules[0];
  });

function check(book, edited, label) {
  const expectedFormula = edited ? 'A1>10' : 'A1>0';
  const [a, c, d, e] = getRules(book);
  assert.deepEqual(
    [a, c, d, e].map((rule) => rule.formulae),
    [[expectedFormula], [expectedFormula], [expectedFormula], ['A1>0']],
    `${label}: formulas`,
  );
  assert.deepEqual(
    [a, c, d, e].map((rule) => rule.style.font),
    [
      { bold: true, ...(edited ? { italic: true } : {}) },
      { bold: true, ...(edited ? { italic: true } : {}) },
      { bold: true, ...(edited ? { italic: true } : {}) },
      { bold: true },
    ],
    `${label}: styles`,
  );
}

let transfers = 0;
let pairs = 0;
for (const [name, Library] of libs) {
  const source = setup(Library);
  const copy = new Library.Workbook();
  copy.model = structuredClone(source.model);
  check(copy, false, `${name} restored`);
  const [a, c, d, e] = getRules(copy);
  assert.equal(a, c, `${name}: same rule on both tabs`);
  assert.notEqual(a, d, `${name}: shallow copy stays distinct`);
  assert.equal(a.style, d.style, `${name}: shared style`);
  assert.notEqual(a.style, e.style, `${name}: independent style`);
  assert.equal(a.formulae, c.formulae, `${name}: cross-tab formula array`);
  assert.equal(a.formulae, d.formulae, `${name}: shallow-copy formula array`);
  assert.notEqual(a.formulae, e.formulae, `${name}: deep-copy formula array`);
  a.formulae[0] = 'A1>10';
  a.style.font.italic = true;
  check(source, false, `${name} source`);
  check(copy, true, `${name} edited`);

  const bytes = await copy.xlsx.writeBuffer();
  for (const [readerName, Reader] of libs) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    check(loaded, true, `${name} -> ${readerName}`);
    const again = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
    check(again, true, `${name} -> ${readerName} second save`);
    pairs++;
  }
  transfers++;
}
console.log(
  `Verified ${transfers} conditional-formatting model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
