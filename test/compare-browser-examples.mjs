#!/usr/bin/env node
// Compare the browser script-tag bundles without importing either package.
// Usage: node test/compare-browser-examples.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { browserScript } from './browser-vm.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const referenceOnly = process.argv.slice(3).includes('--reference');
assert.deepEqual(
  process.argv.slice(3).filter((argument) => argument !== '--reference'),
  [],
  'The only supported option is --reference',
);
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const libraries = [];
for (const suffix of ['.js', '.min.js', '.bare.js', '.bare.min.js']) {
  libraries.push(browserScript(requireRef.resolve('exceljs/dist/exceljs' + suffix), 'ExcelJS'));
  if (!referenceOnly)
    libraries.push(browserScript(resolve(import.meta.dirname, '../dist/excelts' + suffix)));
}

function fixture(Excel) {
  const workbook = new Excel.Workbook();
  workbook.creator = 'browser global check';
  const sheet = workbook.addWorksheet('Records');
  sheet.getCell('A1').value = 'shared text';
  sheet.getCell('B1').value = 'shared text';
  sheet.getCell('C1').value = {
    richText: [{ text: 'formatted ' }, { text: 'content', font: { bold: true } }],
  };
  sheet.getCell('D1').value = { formula: '1+1', result: 2 };
  sheet.getCell('A2').value = 12.5;
  sheet.getCell('A2').numFmt = '0.00';
  sheet.mergeCells('F1:G1');
  sheet.getCell('F1').value = 'merged';
  return workbook;
}

function check(workbook) {
  assert.equal(workbook.creator, 'browser global check');
  assert.deepEqual(
    Array.from(workbook.worksheets, (sheet) => sheet.name),
    ['Records'],
  );
  const sheet = workbook.getWorksheet('Records');
  assert.equal(sheet.getCell('A1').value, 'shared text');
  assert.equal(sheet.getCell('B1').value, 'shared text');
  assert.equal(sheet.getCell('C1').text, 'formatted content');
  assert.deepEqual(
    Array.from(sheet.getCell('C1').value.richText, (part) => part.text),
    ['formatted ', 'content'],
  );
  assert.equal(sheet.getCell('C1').value.richText[1].font.bold, true);
  assert.deepEqual(
    [sheet.getCell('D1').value.formula, sheet.getCell('D1').value.result],
    ['1+1', 2],
  );
  assert.equal(sheet.getCell('A2').value, 12.5);
  assert.equal(sheet.getCell('A2').numFmt, '0.00');
  assert.equal(sheet.getCell('G1').value, 'merged');
  assert.equal(sheet.getCell('G1').master.address, 'F1');
}

// Each reader gets an independent copy in its own realm.
let transfers = 0;
for (const writer of libraries) {
  const bytes = await fixture(writer.api).xlsx.writeBuffer();
  for (const reader of libraries) {
    try {
      const book = new reader.api.Workbook();
      await book.xlsx.load(reader.Bytes.from(bytes));
      check(book);
      transfers++;
    } catch (cause) {
      throw new Error(writer.filename + ' -> ' + reader.filename + ' XLSX transfer failed', {
        cause,
      });
    }
  }
}
const expectedTransfers = referenceOnly ? 16 : 64;
assert.equal(transfers, expectedTransfers);
console.log(
  `Verified ${libraries.length} isolated script globals and ${transfers} document XLSX transfers${referenceOnly ? ' (ExcelJS reference)' : ''}`,
);
