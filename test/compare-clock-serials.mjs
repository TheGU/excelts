#!/usr/bin/env node
// Compare styled time-only serials across document and streaming XLSX APIs.
// Usage: node test/compare-clock-serials.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable } from 'node:stream';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const libs = referenceOnly ? [ExcelJS] : [ExcelJS, await import('@thegu/excelts')];
const serials = [0, 0.5, 0.5 + 500 / 86_400_000];
const format = 'hh:mm:ss';

function fixture(Lib, date1904) {
  const book = new Lib.Workbook();
  book.properties.date1904 = date1904;
  const sheet = book.addWorksheet('Clock');
  for (let i = 0; i < serials.length; i++) {
    sheet.getCell(i + 1, 1).value = serials[i];
    sheet.getCell(i + 1, 1).numFmt = format;
    sheet.getCell(i + 1, 2).value = { formula: 'A' + (i + 1), result: serials[i] };
    sheet.getCell(i + 1, 2).numFmt = format;
  }
  sheet.getCell('C1').value = serials[1];
  return book;
}

function checkRow(row, date1904, numericCache = false) {
  const serial = serials[row.number - 1];
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  const expected = new Date(epoch + Math.round(serial * 86_400_000));
  const direct = row.getCell(1);
  const formula = row.getCell(2);
  assert.equal(direct.numFmt, format);
  assert.deepEqual(direct.value, expected, direct.address);
  assert.equal(formula.numFmt, format);
  assert.equal(formula.formula, direct.address);
  assert.deepEqual(formula.result, numericCache ? serial : expected, formula.address);
  if (row.number === 1) assert.equal(row.getCell(3).value, 0.5);
}

function checkBook(book, date1904) {
  assert.equal(book.properties.date1904 ?? false, date1904);
  const sheet = book.getWorksheet('Clock');
  assert.equal(sheet.rowCount, serials.length);
  for (let i = 1; i <= serials.length; i++) checkRow(sheet.getRow(i), date1904);
}

let transfers = 0;
let saves = 0;
let streams = 0;
for (const date1904 of [false, true]) {
  for (const Writer of libs) {
    const bytes = await fixture(Writer, date1904).xlsx.writeBuffer();
    for (const Reader of libs) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      checkBook(copy, date1904);
      transfers++;
      const second = await copy.xlsx.writeBuffer();
      for (const Next of libs) {
        checkBook(await new Next.Workbook().xlsx.load(second), date1904);
        saves++;
      }
      const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([bytes]), {
        styles: 'cache',
        sharedStrings: 'cache',
      });
      let count = 0;
      for await (const sheet of reader) {
        for await (const row of sheet) {
          assert.equal(row.number, ++count);
          // ExcelJS's streaming reader keeps formula caches numeric.
          checkRow(row, date1904, Reader === ExcelJS);
        }
      }
      assert.equal(count, serials.length);
      streams++;
    }
  }
}
console.log(
  `Verified time-only values in both calendars across ${transfers} transfers, ${saves} second saves and ${streams} streaming reads`,
);
