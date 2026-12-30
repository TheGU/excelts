#!/usr/bin/env node
// Compare preservation of locale-sensitive accounting format IDs.
// Usage: node test/compare-accounting-formats.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';
import {
  accountingBytes,
  accountingIds as ids,
  exportedNumberFormats,
} from './accounting-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, await import('@thegu/excelts')];
function xmlIds(bytes) {
  const { cells } = exportedNumberFormats(bytes);
  return ids.map((_, i) => cells.get('A' + (i + 1)));
}

function checkRow(row, styles = true) {
  for (const col of [1, 2, 3]) {
    const cell = row.getCell(col);
    assert.equal(cell.value, -1234.56, cell.address);
    assert.equal(cell.numFmt, undefined, cell.address);
  }
  assert.equal(row.getCell(2).font?.bold, styles ? true : undefined);
}

async function streamRead(Reader, bytes, styles) {
  const input = Reader === ExcelJS ? metadataFirst(bytes) : bytes;
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([input]), {
    styles,
    sharedStrings: 'cache',
  });
  let rows = 0;
  for await (const sheet of reader) {
    for await (const row of sheet) {
      assert.equal(row.number, ++rows);
      checkRow(row, styles === 'cache');
    }
  }
  assert.equal(rows, ids.length);
}

let reads = 0;
let saves = 0;
for (const Writer of libraries) {
  const bytes = await accountingBytes(Writer);
  assert.deepEqual(xmlIds(bytes), ids);
  for (const Reader of libraries) {
    const book = await new Reader.Workbook().xlsx.load(bytes);
    for (const i of ids.keys()) checkRow(book.getWorksheet('Accounting').getRow(i + 1));
    for (const styles of ['cache', 'ignore']) await streamRead(Reader, bytes, styles);
    reads++;
    const second = await book.xlsx.writeBuffer();
    assert.deepEqual(xmlIds(second), Reader === ExcelJS ? ids.map(() => 0) : ids);
    for (const Next of libraries) {
      const reloaded = await new Next.Workbook().xlsx.load(second);
      for (const i of ids.keys()) checkRow(reloaded.getWorksheet('Accounting').getRow(i + 1));
      saves++;
    }
  }
}
console.log(
  `Verified eight accounting IDs across ${reads} document reads, ${2 * reads} streaming reads and ${saves} second saves`,
);
