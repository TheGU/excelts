#!/usr/bin/env node
// Compare document row markers after unmerging. Run ExcelJS only with --reference.
// Usage: node test/compare-cleared-row-xml.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function make(Excel, populated, visit) {
  const book = new Excel.Workbook();
  const sheet = book.addWorksheet('Rows');
  if (populated) sheet.getCell('B2').value = 'master';
  sheet.mergeCells('B2:D5');
  // Touch a follower before clearing, then leave another follower unvisited.
  if (visit) sheet.getCell('C3');
  sheet.unMergeCells('B2:D5');
  sheet.mergeCells('F3:H6');
  sheet.unMergeCells('F3:H6');
  sheet.getCell('J4').value = 'ordinary gap row';
  sheet.getRow(7).height = 31;
  sheet.mergeCells('A8:C9');
  sheet.unMergeCells('A8:C9');
  sheet.getRow(8).values = ['replacement'];
  sheet.getRow(9).values = [];
  sheet.mergeCells('G11:H12');
  sheet.unMergeCells('G11:H12');
  return book;
}

function xmlRows(bytes) {
  const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/worksheets/sheet1.xml']);
  const rows = [...xml.matchAll(/<row\b[^>]*\br="(\d+)"[^>]*>/g)].map((m) => Number(m[1]));
  assert.deepEqual(
    rows,
    [...new Set(rows)].sort((a, b) => a - b),
    'XML rows are sorted and unique',
  );
  return rows;
}

function inspect(book) {
  const sheet = book.getWorksheet('Rows');
  const rows = [];
  for (let n = 1; n <= 12; n++) {
    const row = sheet.findRow(n);
    if (!row) continue;
    rows.push({
      number: n,
      cellCount: row.cellCount,
      values: [1, 2, 3, 4, 6, 10].map((c) => row.findCell(c)?.value ?? null),
      height: row.height,
    });
  }
  return { rowCount: sheet.rowCount, actualRowCount: sheet.actualRowCount, rows };
}

let transfers = 0,
  secondReads = 0;
for (const populated of [false, true]) {
  const bytes = await make(ExcelJS, populated, false).xlsx.writeBuffer();
  const first = await new ExcelJS.Workbook().xlsx.load(bytes);
  const firstView = inspect(first);
  const secondBytes = await first.xlsx.writeBuffer();
  const secondView = inspect(await new ExcelJS.Workbook().xlsx.load(secondBytes));
  assert.deepEqual(xmlRows(bytes), [2, 3, 4, 5, 6, 7, 8, 11, 12]);
  assert.deepEqual(xmlRows(secondBytes), populated ? [2, 4, 7, 8] : [4, 7, 8]);
  for (const visit of [false, true])
    for (const Writer of libraries) {
      const written = await make(Writer, populated, visit).xlsx.writeBuffer();
      assert.deepEqual(xmlRows(written), xmlRows(bytes));
      for (const Reader of libraries) {
        const loaded = await new Reader.Workbook().xlsx.load(written);
        assert.deepEqual(inspect(loaded), firstView);
        transfers++;
        const saved = await loaded.xlsx.writeBuffer();
        assert.deepEqual(xmlRows(saved), xmlRows(secondBytes));
        for (const Next of libraries) {
          assert.deepEqual(inspect(await new Next.Workbook().xlsx.load(saved)), secondView);
          secondReads++;
        }
      }
    }
}
console.log(
  `Verified four cleared row layouts, ${transfers} transfers and ${secondReads} second reads`,
);
