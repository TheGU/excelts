#!/usr/bin/env node
// Compare Column.defn reset semantics with ExcelJS 4.4.0.
// Usage: node test/compare-column-resets.mjs /tmp/excelts-reference [--reference]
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
const resets = [null, undefined, false, 0, ''];

function define(column, key) {
  column.defn = {
    key,
    header: `${key} header`,
    width: 18,
    hidden: true,
    outlineLevel: 2,
    style: { numFmt: '0.0', font: { bold: true } },
  };
}

function checkReset(column, key) {
  assert.equal(column.key, undefined, `${key}: declared key is cleared`);
  assert.equal(column.header, undefined, `${key}: header is cleared`);
  assert.equal(column.width, undefined, `${key}: width is cleared`);
  assert.deepEqual(column.style, {}, `${key}: style is cleared`);
  assert.equal(column.outlineLevel, 0, `${key}: outline level is cleared`);
  assert.equal(column.hidden, true, `${key}: hidden state remains`);
}

async function write(Writer, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  const sheet = book.addWorksheet('Resets');
  const original = sheet.getColumn(1);
  define(original, 'amount');
  assert.equal(sheet.getColumnKey('amount'), original);
  const existing = sheet.getCell('A2');
  existing.value = 7;
  existing.numFmt = '0.0';
  original.defn = null;
  checkReset(original, 'null');
  assert.equal(sheet.getColumnKey('amount'), original);

  const columns = [];
  for (const [index, value] of resets.entries()) {
    const column = sheet.getColumn(index + 2);
    const key = `reset${index}`;
    define(column, key);
    assert.equal(sheet.getColumnKey(key), column);
    const oldCell = sheet.getCell(2, index + 2);
    oldCell.value = index + 20;
    column.defn = value;
    checkReset(column, key);
    assert.equal(sheet.getColumnKey(key), column);
    columns.push({ key, value: index + 30 });
  }

  const control = sheet.getColumn(7);
  define(control, 'control');
  control.defn = {};
  assert.equal(control.key, undefined);
  assert.equal(control.header, undefined);
  assert.equal(control.width, 9, 'empty definition follows regular defaults');
  assert.deepEqual(control.style, {});
  assert.equal(control.outlineLevel, 0);
  assert.equal(control.hidden, false);
  assert.equal(sheet.getColumnKey('control'), undefined);

  // A reset clears the column's declared key but leaves the worksheet key map intact.
  original.key = 'rebound';
  assert.equal(original.key, 'rebound');
  assert.equal(sheet.getColumnKey('amount'), original);
  assert.equal(sheet.getColumnKey('rebound'), original);
  const row = sheet.addRow({
    amount: 11,
    rebound: 12,
    control: 44,
    ...Object.fromEntries(columns.map(({ key, value }) => [key, value])),
  });
  assert.equal(row.getCell(1).value, 12);
  columns.forEach(({ value }, index) => assert.equal(row.getCell(index + 2).value, value));

  if (streaming) {
    sheet.getRow(1).commit();
    sheet.getRow(2).commit();
    row.commit();
    await book.commit();
    return book.stream.read();
  }
  return book.xlsx.writeBuffer();
}

function checkSaved(copy) {
  const sheet = copy.getWorksheet('Resets');
  assert.equal(sheet.getCell('A2').value, 7);
  assert.equal(sheet.getCell('A2').numFmt, '0.0');
  assert.equal(sheet.getCell('A3').value, 12);
  for (let i = 0; i < resets.length; i++) {
    assert.equal(sheet.getColumn(i + 2).hidden, true);
    assert.equal(sheet.getCell(1, i + 2).value, `reset${i} header`);
    assert.equal(sheet.getCell(2, i + 2).numFmt, '0.0');
    assert.equal(sheet.getCell(3, i + 2).numFmt, undefined);
    assert.equal(sheet.getCell(2, i + 2).value, i + 20);
    assert.equal(sheet.getCell(3, i + 2).value, i + 30);
  }
  assert.equal(sheet.getCell('G3').value, null);
}

let transfers = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      checkSaved(copy);
      const saved = await copy.xlsx.writeBuffer();
      for (const Next of libraries) checkSaved(await new Next.Workbook().xlsx.load(saved));
      transfers++;
    }
  }
}
console.log(
  `Verified Column.defn reset semantics across ${transfers} document and streaming transfers and ${transfers * libraries.length} second reads`,
);
