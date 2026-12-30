#!/usr/bin/env node
// Usage: node test/compare-format-escapes.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

// The ExcelJS writer emits the literal sequence into XML. Its reader
// keeps the OOXML escape text and removes format backslashes.
const formats = ['0"_x0041_"', '0"_x005F_x0041_"', '0"\\x"', '0"& < >"', '0"_x000D_"'];
const fromReference = ['0"A"', '0"_x0041_"', '0"\\x"', '0"& < >"', '0"\r"'];
const seenByReference = [
  '0"_x005F_x0041_"',
  '0"_x005F_x005F_x005F_x0041_"',
  '0"x"',
  '0"& < >"',
  '0"_x005F_x000D_"',
];

async function write(Writer, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  const sheet = book.addWorksheet('Formats');
  for (const code of formats) sheet.addRow([42]).getCell(1).numFmt = code;
  if (!streaming) return book.xlsx.writeBuffer();
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

function format(row) {
  const cell = row.getCell(1);
  assert.equal(cell.value, 42);
  return cell.numFmt;
}
function check(book, expected) {
  const sheet = book.getWorksheet('Formats');
  assert.equal(sheet.rowCount, formats.length);
  assert.deepEqual(sheet.getRows(1, formats.length).map(format), expected);
}

let reads = 0;
for (const Writer of libraries)
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const expected =
        Reader === ExcelJS
          ? Writer === ExcelJS
            ? formats.map((code) => code.replace('\\x', 'x'))
            : seenByReference
          : Writer === ExcelJS
            ? fromReference
            : formats;
      const book = await new Reader.Workbook().xlsx.load(bytes);
      check(book, expected);
      const observed = [];
      // Preserve the original entry order on both document readers and ExcelTS streams.
      const input = Reader === ExcelJS ? metadataFirst(bytes) : bytes;
      const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([input]), {
        styles: 'cache',
        sharedStrings: 'cache',
      });
      for await (const sheet of reader) for await (const row of sheet) observed.push(format(row));
      assert.deepEqual(observed, expected);
      check(await new Reader.Workbook().xlsx.load(await book.xlsx.writeBuffer()), expected);
      reads++;
    }
  }
console.log(
  `Checked ${formats.length} format strings in ${reads} document reads, streaming reads and second saves`,
);
