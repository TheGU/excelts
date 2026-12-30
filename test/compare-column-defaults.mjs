#!/usr/bin/env node
// Compare column property setters against row and cell defaults.
// Usage: node test/compare-column-defaults.mjs /tmp/excelts-reference [--reference]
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

const font = (bold, italic, color) => ({ bold, italic, color: { argb: color } });

function snapshot(sheet) {
  return ['A1', 'C1', 'D1', 'A3', 'C3', 'D3', 'C5', 'D5'].map((address) => {
    const cell = sheet.getCell(address);
    return [address, structuredClone(cell.font), cell.numFmt];
  });
}

function exercise(Writer) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Defaults');

  // Existing cells carry both row defaults and explicit, conflicting styles.
  sheet.getCell('A1').value = 'anchor';
  sheet.getCell('D1').value = 'existing target';
  sheet.getCell('D1').font = font(false, false, 'FF111111');
  sheet.getCell('D1').numFmt = '0.0';
  sheet.getRow(1).font = font(true, false, 'FF222222');
  sheet.getRow(1).numFmt = '0.00';
  sheet.getColumn(3).font = font(false, true, 'FF333333');
  sheet.getColumn(3).numFmt = '0.000';
  // Mutate a nested property after assignment to catch detached style copies.
  sheet.getColumn(3).font.color.argb = 'FF444444';

  // Allocated blanks are relevant even without a value. Future rows should
  // receive the column properties when they are subsequently populated.
  sheet.getRow(3).getCell(3);
  sheet.getCell('A3').value = 'later row anchor';
  sheet.getColumn(4).font = font(false, true, 'FF555555');
  sheet.getColumn(4).numFmt = '0.0000';
  sheet.getColumn(4).font.color.argb = 'FF666666';
  sheet.getCell('D3').value = 42;
  sheet.getCell('C5').value = 7;
  sheet.getCell('D5').value = 8;

  return { book, result: snapshot(sheet) };
}

const reference = exercise(ExcelJS);
const referenceBytes = await reference.book.xlsx.writeBuffer();
const referenceReadback = await new ExcelJS.Workbook().xlsx.load(referenceBytes);
const referenceExpected = snapshot(referenceReadback.getWorksheet('Defaults'));
for (const Writer of libraries) {
  const { book, result } = exercise(Writer);
  assert.deepEqual(
    result,
    reference.result,
    `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} live values`,
  );
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      snapshot(copy.getWorksheet('Defaults')),
      referenceExpected,
      `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} writer to ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'} reader`,
    );
    const saved = await copy.xlsx.writeBuffer();
    for (const SecondReader of libraries) {
      const again = await new SecondReader.Workbook().xlsx.load(saved);
      assert.deepEqual(
        snapshot(again.getWorksheet('Defaults')),
        referenceExpected,
        'second save/read transfer',
      );
    }
  }
}

for (const Writer of libraries) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = book.addWorksheet('Defaults');
  const row = sheet.addRow(['Title']);
  row.font = { bold: true };
  row.numFmt = '0%';
  const col = sheet.getColumn(3);
  col.font = { italic: true };
  col.numFmt = '0.000';
  assert.equal(row.cellCount, 3);
  assert.equal(row.findCell(3).font.italic, true);
  row.commit();
  await book.commit();
  const bytes = book.stream.read();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const blank = copy.getWorksheet().findCell(1, 3);
    assert.equal(blank.value, null);
    assert.equal(blank.font.italic, true);
    assert.equal(blank.numFmt, '0.000');
  }
}

console.log(
  `Verified column defaults across ${2 * libraries.length ** 2} transfers and ${libraries.length ** 3} second saves.`,
);
