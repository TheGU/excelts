#!/usr/bin/env node
// Compare preservation of locale-sensitive built-in format IDs.
// Usage: node test/compare-locale-formats.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';
import {
  exportedNumberFormats,
  isLocaleDate,
  localeBytes,
  localeIds as ids,
  serialDate,
} from './accounting-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, await import('@thegu/excelts')];

function checkFormats(bytes, expected) {
  const { cells } = exportedNumberFormats(bytes);
  for (const [i, id] of expected.entries()) {
    assert.equal(cells.get('A' + (i + 1)), id);
    assert.equal(cells.get('B' + (i + 1)), id);
    assert.equal(cells.get('C' + (i + 1)), 0);
  }
}

// ExcelTS reads the East Asian dates as dates. ExcelJS reads their serial numbers
// and drops the format on a save, after which both libraries read a number.
function checkRow(Reader, row, i, formats, date1904) {
  const dates = Reader !== ExcelJS && isLocaleDate(formats[i]);
  const [value, result] = [45292.5, 0.5].map((serial) =>
    dates ? serialDate(serial, date1904) : serial,
  );
  const a = row.getCell(1);
  const b = row.getCell(2);
  const c = row.getCell(3);
  assert.deepEqual(a.value, value, a.address);
  assert.deepEqual(b.value, { formula: 'A' + (i + 1), result }, b.address);
  assert.equal(c.value, 45292.5, c.address);
  assert.equal(a.numFmt, undefined, a.address);
  assert.equal(b.numFmt, undefined, b.address);
  assert.equal(c.numFmt, undefined, c.address);
}

async function streamRead(Reader, bytes, date1904) {
  const input = Reader === ExcelJS ? metadataFirst(bytes) : bytes;
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([input]), {
    styles: 'cache',
    sharedStrings: 'cache',
  });
  let rows = 0;
  for await (const sheet of reader) {
    for await (const row of sheet) {
      assert.equal(row.number, ++rows);
      checkRow(Reader, row, rows - 1, ids, date1904);
    }
  }
  assert.equal(rows, ids.length);
}

let reads = 0;
let saves = 0;
for (const date1904 of [false, true]) {
  for (const Writer of libraries) {
    const bytes = await localeBytes(Writer, date1904);
    checkFormats(bytes, ids);
    for (const Reader of libraries) {
      const book = await new Reader.Workbook().xlsx.load(bytes);
      assert.equal(Boolean(book.properties.date1904), date1904);
      const sheet = book.getWorksheet('Locale');
      assert.equal(sheet.rowCount, ids.length);
      for (const i of ids.keys()) checkRow(Reader, sheet.getRow(i + 1), i, ids, date1904);
      await streamRead(Reader, bytes, date1904);
      reads++;
      const second = await book.xlsx.writeBuffer();
      const expected = Reader === ExcelJS ? ids.map(() => 0) : ids;
      checkFormats(second, expected);
      for (const Next of libraries) {
        const reloaded = await new Next.Workbook().xlsx.load(second);
        assert.equal(Boolean(reloaded.properties.date1904), date1904);
        const nextSheet = reloaded.getWorksheet('Locale');
        assert.equal(nextSheet.rowCount, ids.length);
        for (const i of ids.keys()) checkRow(Next, nextSheet.getRow(i + 1), i, expected, date1904);
        saves++;
      }
    }
  }
}
console.log(
  `Verified ${ids.length} locale IDs across ${reads} document reads, ${reads} styled streaming reads and ${saves} second saves for both calendars`,
);
