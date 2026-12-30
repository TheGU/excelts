#!/usr/bin/env node
// Compare shared formula translation at Unicode and external-name boundaries.
// Usage: node test/compare-formula-names.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import ExcelTS from '@thegu/excelts';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');

const formulas = [
  {
    master: 'SUM(𐐀A1,A1𐐀,A1́,éA1,A1)',
    exceljs: 'SUM(𐐀B2,B2𐐀,B2́,éB2,B2)',
    excelts: 'SUM(𐐀A1,A1𐐀,A1́,éA1,B2)',
  },
  { master: 'SUM([1]A1!B2)', exceljs: 'SUM([1]A1!C3)', excelts: 'SUM([1]A1!C3)' },
  { master: 'SUM([2]A1:B2!C3)', exceljs: 'SUM([2]B2:B2!D4)', excelts: 'SUM([2]A1:B2!D4)' },
  {
    master: "SUM('[Book.xlsx]Q1 2025'!B2)",
    exceljs: "SUM('[Book.xlsx]R2 2025'!C3)",
    excelts: "SUM('[Book.xlsx]Q1 2025'!C3)",
  },
];

function build(lib) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet('Formulas');
  for (const [i, item] of formulas.entries()) {
    const top = 2 + i * 3;
    sheet.fillFormula(`B${top}:C${top + 1}`, item.master, [1, 2, 3, 4]);
  }
  return book;
}

function checkSheet(sheet, libName, stage) {
  for (const [i, item] of formulas.entries()) {
    const row = 2 + i * 3;
    const master = sheet.getCell(`B${row}`);
    const follower = sheet.getCell(`C${row + 1}`);
    const translated = item[libName];
    assert.equal(master.formula, item.master, `${stage}: ${item.master} master formula`);
    assert.equal(master.result, 1, `${stage}: ${item.master} master cache`);
    assert.deepEqual(
      master.value,
      {
        formula: item.master,
        ref: `B${row}:C${row + 1}`,
        shareType: 'shared',
        result: 1,
      },
      `${stage}: ${item.master} master value`,
    );
    assert.equal(follower.formula, translated, `${stage}: ${item.master} follower formula`);
    assert.deepEqual(
      follower.value,
      { sharedFormula: `B${row}`, result: 4 },
      `${stage}: follower value`,
    );
    assert.equal(follower.result, 4, `${stage}: follower cache`);
  }
}

for (const [Writer, writerName] of [
  [ExcelJS, 'exceljs'],
  [ExcelTS, 'excelts'],
]) {
  const book = build(Writer);
  checkSheet(book.getWorksheet('Formulas'), writerName, `${writerName} before write`);
  const bytes = await book.xlsx.writeBuffer();
  for (const [Reader, readerName] of [
    [ExcelJS, 'exceljs'],
    [ExcelTS, 'excelts'],
  ]) {
    const copy = new Reader.Workbook();
    await copy.xlsx.load(bytes);
    checkSheet(copy.getWorksheet('Formulas'), readerName, `${writerName} → ${readerName}`);
  }
}

console.log('Verified Unicode and external qualifier shared formulas across four transfers');
