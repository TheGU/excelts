#!/usr/bin/env node
// Compare decimal column keys with worksheet coordinate pairs.
// Usage: node test/compare-decimal-column-keys.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function setup(Writer, streaming) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  const sheet = book.addWorksheet('Decimal key');
  sheet.getColumn(4).key = '3';
  sheet.getCell('C2').value = 'column C';
  sheet.getCell('D2').value = 'column D';
  sheet.addRow({ 3: 'keyed object value' });
  return { book, sheet };
}

function checkLive(sheet, checkFind, label) {
  assert.equal(
    sheet.getCell(2, '3').value,
    'column C',
    `${label}: numeric row and decimal column string`,
  );
  assert.equal(
    sheet.getCell('2', '3').value,
    'column C',
    `${label}: string row and decimal column string`,
  );
  if (checkFind) {
    assert.equal(sheet.findCell(2, '3').value, 'column C', `${label}: findCell`);
  }
  assert.equal(sheet.getRow(2).getCell('3').value, 'column D', `${label}: row key lookup`);
  assert.equal(sheet.getColumn('3').number, 4, `${label}: column key lookup`);
  assert.equal(
    sheet.getRow(3).getCell(4).value,
    'keyed object value',
    `${label}: keyed object import`,
  );
}

function checkReadback(sheet, label) {
  assert.equal(sheet.getCell('C2').value, 'updated C', `${label}: C2`);
  assert.equal(sheet.getCell('D2').value, 'column D', `${label}: D2`);
  assert.equal(
    sheet.getCell('D3').value,
    'keyed object value',
    `${label}: keyed object value at D3`,
  );
}

let transfers = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const { book, sheet } = setup(Writer, streaming);
    const writerName = `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} ${streaming ? 'streaming' : 'document'}`;
    // ExcelJS's streaming findCell looks for address.column instead of col.
    checkLive(sheet, !streaming || Writer !== ExcelJS, writerName);
    sheet.getCell('2', '3').value = 'updated C';
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const readerName = Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS';
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      checkReadback(copy.getWorksheet('Decimal key'), `${writerName} to ${readerName} reader`);
      transfers++;
    }
  }
}
console.log(`Verified decimal column keys across ${transfers} XLSX transfers`);
