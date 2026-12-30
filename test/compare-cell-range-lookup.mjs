#!/usr/bin/env node
// Compare non-allocating cell lookup and bounded range-address lookup.
// Usage: node test/compare-cell-range-lookup.mjs /tmp/excelts-reference [--reference]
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

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
    const sheet = book.addWorksheet('Lookup');
    assert.equal(sheet.findCell('B2:D4'), undefined);
    assert.equal(sheet.findCell('B2'), undefined);
    sheet.getCell('B2:D4').value = 'first';
    sheet.getCell('D4:B2').value = 'last';
    const first = sheet.getCell(2, 2);
    const last = sheet.getCell('D4');
    // ExcelJS streaming findCell misses even an existing single address.
    const misses = streaming && Writer === ExcelJS;
    assert.ok(sheet.findCell('B2') === (misses ? undefined : first));
    for (const ref of ['B2:D4', '$B$2:$D$4', 'B2:B2']) {
      assert.ok(sheet.findCell(ref) === (misses ? undefined : first), 'find ' + ref);
      assert.ok(sheet.getCell(ref) === first, 'get ' + ref);
    }
    assert.ok(sheet.getCell('D4:B2') === last);
    assert.ok(sheet.findCell('D4:B2') === (misses ? undefined : last));
    assert.equal(sheet.findCell('C3:D4'), undefined);
    assert.equal(sheet.findCell('C3'), undefined);
    assert.equal(sheet.getCell('A1:XFD1048576').address, 'A1');
    assert.equal(sheet.findCell('XFD1048576'), undefined);
    if (!streaming) {
      assert.equal(sheet.rowCount, 4);
      assert.equal(sheet.columnCount, 4);
    }
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const saved = (await new Reader.Workbook().xlsx.load(bytes)).getWorksheet('Lookup');
      assert.equal(saved.findCell('B2:D4').value, 'first');
      assert.equal(saved.getCell('D4:B2').value, 'last');
      assert.equal(saved.findCell('C3'), undefined);
      assert.equal(saved.rowCount, 4);
      assert.equal(saved.columnCount, 4);
    }
  }
}
console.log(
  referenceOnly
    ? 'Verified ExcelJS range lookup endpoints'
    : 'Verified first endpoints and sparse lookup across eight XLSX transfers',
);
