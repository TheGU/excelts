#!/usr/bin/env node
// Compare Worksheet.getCell overload forwarding for document and streaming sheets.
// Usage: node test/compare-cell-forwarding.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function checkForwarding(sheet, library) {
  const address = sheet.getCell('A1');
  assert.equal(sheet.getCell('A1'), address, 'local A1');
  assert.equal(sheet.getCell('A1', undefined), address, 'local A1 with undefined');
  const pair = sheet.getCell('$C$2', undefined);
  for (const row of [2, '2'])
    for (const column of [3, '3']) assert.equal(sheet.getCell(row, column), pair);
  // ExcelJS truncates fractional row numbers. ExcelTS rejects them before allocation.
  for (const row of [2.5, '2.5']) {
    if (library === ExcelJS) assert.equal(sheet.getCell(row, 3), pair);
    else assert.throws(() => sheet.getCell(row, 3), RangeError);
  }
  assert.equal(sheet.findRow(7), undefined);
  assert.throws(() => sheet.getCell(7));
  assert.throws(() => sheet.getCell(7, undefined));
  assert.equal(sheet.findRow(7), undefined);
  assert.equal(sheet.lastRow.number, 2);
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
    const sheet = book.addWorksheet('Forwarding');
    checkForwarding(sheet, Writer);
    sheet.getCell('A1').value = 'address';
    sheet.getCell(2, 3).value = 'pair';

    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const loadedSheet = loaded.getWorksheet('Forwarding');
      checkForwarding(loadedSheet, Reader);
      assert.equal(loadedSheet.getCell('A1').value, 'address');
      assert.equal(loadedSheet.getCell(2, 3).value, 'pair');

      const secondSave = await loaded.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        const second = await new SecondReader.Workbook().xlsx.load(secondSave);
        const secondSheet = second.getWorksheet('Forwarding');
        checkForwarding(secondSheet, SecondReader);
        assert.equal(secondSheet.getCell('A1').value, 'address');
        assert.equal(secondSheet.getCell(2, 3).value, 'pair');
      }
    }
  }
}

console.log(
  referenceOnly
    ? 'Verified ExcelJS 4.4.0 getCell forwarding for document and streaming worksheets'
    : 'Verified getCell forwarding across document and streaming writers, both readers and second saves',
);
