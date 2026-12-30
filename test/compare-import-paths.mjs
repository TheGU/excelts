#!/usr/bin/env node
// Check the historical Node import paths against ExcelJS 4.4.0.
// Usage: node test/compare-import-paths.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const referencePaths = ['exceljs/dist/es5', 'exceljs/dist/es5/index.js'];
const exceljs = referencePaths.map((path) => ref(path));
const ownRequire = createRequire(import.meta.url);
const exceltsPaths = ['@thegu/excelts/dist/es5', '@thegu/excelts/dist/es5/index.js'];
const excelts = referenceOnly ? [] : exceltsPaths.map((path) => ownRequire(path));

function checkExports(api) {
  assert.equal(typeof api.Workbook, 'function');
  assert.equal(typeof api.ModelContainer, 'function');
  assert.equal(api.ValueType.Formula, 6);
  assert.equal(typeof api.stream.xlsx.WorkbookWriter, 'function');
  assert.equal(typeof api.stream.xlsx.WorkbookReader, 'function');
}
for (const api of [...exceljs, ...excelts]) checkExports(api);
assert.equal(exceljs[0].Workbook, exceljs[1].Workbook);
assert.equal(exceljs[0].ModelContainer, exceljs[1].ModelContainer);
// ExcelJS ships two implementations. ExcelTS aliases its single modern build.
assert.notEqual(exceljs[0].Workbook, ref('exceljs').Workbook);
for (const api of excelts) assert.equal(api, ownRequire('@thegu/excelts'));

function checkReport(book) {
  const sheet = book.getWorksheet('Import paths');
  assert.equal(sheet.getCell('A1').value, 12);
  assert.equal(sheet.getCell('A1').numFmt, '$#,##0.00');
  assert.deepEqual(sheet.getCell('A2').value, { formula: 'A1*2', result: 24 });
}

const entries = [...exceljs, ...excelts];
for (const writer of entries) {
  const source = new writer.Workbook();
  const sheet = source.addWorksheet('Import paths');
  sheet.getCell('A1').value = 12;
  sheet.getCell('A1').numFmt = '$#,##0.00';
  sheet.getCell('A2').value = { formula: 'A1*2', result: 24 };
  const bytes = await source.xlsx.writeBuffer();
  for (const reader of entries) {
    const book = await new reader.Workbook().xlsx.load(bytes);
    checkReport(book);
    const saved = await book.xlsx.writeBuffer();
    checkReport(await new writer.Workbook().xlsx.load(saved));
  }
}
console.log(`Checked ${entries.length ** 2} import path transfers and second saves`);
