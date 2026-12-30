#!/usr/bin/env node
// Compare Column.defn style identity and edits with ExcelJS 4.4.0.
// Usage: node test/compare-column-definitions.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

async function write(Writer, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  const sheet = book.addWorksheet('Definitions');
  const style = { font: { bold: true }, numFmt: '0.0' };
  const column = sheet.getColumn(1);
  column.defn = { key: 'amount', header: 'Amount', style, width: 14 };
  style.font.italic = true;
  style.numFmt = '0.00';
  const header = sheet.getRow(1).getCell(1);
  assert.equal(column.key, 'amount');
  assert.equal(column.width, 14);
  assert.equal(column.style, style, 'column retains the input style object');
  assert.equal(column.defn.style, style, 'column definition returns the input style object');
  assert.equal(column.style.font, style.font, 'column retains the input font object');
  assert.equal(header.style.font, style.font, 'header shares the input font object');
  assert.equal(column.style.numFmt, '0.00');
  assert.equal(header.style.numFmt, '0.0', 'header keeps the original scalar format');
  const replaced = sheet.getColumn(2);
  replaced.defn = { header: 'Other', style };
  const replacement = { font: { underline: true }, numFmt: '0%' };
  replaced.defn = { key: 'ratio', style: replacement, width: 16 };
  assert.equal(replaced.style, replacement);
  assert.equal(sheet.getCell('B1').font, style.font);
  if (streaming) sheet.getRow(1).commit();
  const row = sheet.addRow({ amount: 12.34, ratio: 0.5 });
  const second = row.getCell(1);
  assert.equal(second.style.font, style.font, 'later cell shares the input font object');
  assert.equal(second.style.numFmt, '0.00', 'later cell receives the edited format');
  assert.equal(row.getCell(2).font, replacement.font);
  if (streaming) {
    row.commit();
    await book.commit();
    return book.stream.read();
  }
  return book.xlsx.writeBuffer();
}

function check(copy) {
  const sheet = copy.getWorksheet('Definitions');
  assert.equal(sheet.getColumn(1).width, 14);
  assert.equal(sheet.getColumn(1).numFmt, '0.00');
  assert.equal(sheet.getCell('B1').value, 'Other');
  assert.equal(sheet.getCell('B1').font.italic, true);
  assert.equal(sheet.getCell('B2').value, 0.5);
  assert.equal(sheet.getCell('B2').font.underline, true);
  assert.equal(sheet.getCell('B2').numFmt, '0%');
  assert.equal(sheet.getCell('A1').value, 'Amount');
  assert.equal(sheet.getCell('A2').value, 12.34);
  assert.equal(sheet.getCell('A1').font.bold, true);
  assert.equal(sheet.getCell('A1').font.italic, true);
  assert.equal(sheet.getCell('A2').font.bold, true);
  assert.equal(sheet.getCell('A2').font.italic, true);
  assert.equal(sheet.getCell('A1').numFmt, '0.0');
  assert.equal(sheet.getCell('A2').numFmt, '0.00');
}

let transfers = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      check(copy);
      const saved = await copy.xlsx.writeBuffer();
      for (const Next of libraries) check(await new Next.Workbook().xlsx.load(saved));
      transfers++;
    }
  }
}
console.log(
  `Verified Column.defn identity and formatting across ${transfers} document and streaming transfers and ${transfers * libraries.length} second reads`,
);
