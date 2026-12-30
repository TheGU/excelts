#!/usr/bin/env node
// Compare Column.equivalentTo and toString with ExcelJS 4.4.0.
// Usage: node test/compare-column-equivalence.mjs /tmp/excelts-reference [--reference]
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

function columns(Writer) {
  const sheet = new Writer.Workbook().addWorksheet('Columns');
  return [sheet.getColumn(1), sheet.getColumn(2)];
}

for (const Writer of libraries) {
  const [a, b] = columns(Writer);
  a.width = b.width = 17;
  a.hidden = b.hidden = true;
  a.outlineLevel = b.outlineLevel = 2;
  a.key = 'one';
  a.header = 'A';
  b.key = 'two';
  b.header = 'B';
  a.style = { font: { bold: true, color: { argb: 'FFFF0000' } }, numFmt: '0.00' };
  b.style = { numFmt: '0.00', font: { color: { argb: 'FFFF0000' }, bold: true } };
  assert.equal(a.equivalentTo(b), true, 'style property order and key/header are ignored');
  b.style.font.color.argb = 'FF00FF00';
  assert.equal(a.equivalentTo(b), false, 'nested color differences matter');
  b.style.font.color.argb = 'FFFF0000';
  b.width++;
  assert.equal(a.equivalentTo(b), false, 'width differences matter');
  b.width--;
  b.outlineLevel++;
  assert.equal(a.equivalentTo(b), false, 'outline differences matter');
  b.outlineLevel--;
  b.hidden = false;
  assert.equal(a.equivalentTo(b), false, 'visibility differences matter');
  b.hidden = true;
  b.style.font = { bold: true, color: { argb: 'FFFF0000' }, italic: undefined };
  assert.equal(
    a.equivalentTo(b),
    false,
    'explicit undefined style fields differ from omitted fields',
  );
}

for (const Writer of libraries) {
  const [unset, empty] = columns(Writer);
  empty.header = [];
  assert.equal(unset.toString(), '{"headers":[null]}');
  assert.equal(empty.toString(), '{}');
}

for (const Writer of libraries) {
  for (const field of ['font', 'numFmt', 'alignment', 'fill', 'border', 'protection']) {
    const [a, b] = columns(Writer);
    a[field] = undefined;
    assert.equal(a.equivalentTo(b), false, `explicit ${field} clear`);
    b.style = { [field]: undefined };
    assert.equal(a.equivalentTo(b), true, `matching ${field} clear`);
  }
  const [a, b] = columns(Writer);
  a.font = { color: { argb: 'ff123abc' } };
  b.font = { color: { argb: 'FF123ABC' } };
  assert.equal(a.equivalentTo(b), false, 'colors compare before normalization');
  b.font.color.argb = 'ff123abc';
  assert.equal(a.equivalentTo(b), true);
  const stops = [
    { position: 0, color: { theme: 2 } },
    { position: 1, color: { theme: 3 } },
  ];
  a.fill = { type: 'gradient', gradient: 'angle', degree: 45, stops };
  b.fill = structuredClone(a.fill);
  assert.equal(a.equivalentTo(b), true);
  b.fill.stops.reverse();
  assert.equal(a.equivalentTo(b), false, 'gradient order');
}

async function save(Writer, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  const sheet = book.addWorksheet('Styles');
  const first = sheet.getColumn(1);
  const second = sheet.getColumn(2);
  first.width = second.width = 17;
  first.hidden = second.hidden = true;
  first.outlineLevel = second.outlineLevel = 2;
  first.style = { font: { bold: true, color: { argb: 'FFFF0000' } }, numFmt: '0.00' };
  second.style = { numFmt: '0.00', font: { color: { argb: 'FFFF0000' }, bold: true } };
  sheet.getCell('A2').value = 12.5;
  sheet.getCell('B2').value = 12.5;
  if (streaming) {
    sheet.getRow(1).commit();
    sheet.getRow(2).commit();
    await book.commit();
    return book.stream.read();
  }
  return book.xlsx.writeBuffer();
}

function checkSaved(book) {
  const sheet = book.getWorksheet('Styles');
  for (const letter of ['A', 'B']) {
    const column = sheet.getColumn(`${letter}`);
    const cell = sheet.getCell(`${letter}2`);
    assert.equal(column.width, 17);
    assert.equal(column.hidden, true);
    assert.equal(column.outlineLevel, 2);
    assert.equal(cell.value, 12.5);
    assert.equal(cell.numFmt, '0.00');
    assert.deepEqual(cell.font, { bold: true, color: { argb: 'FFFF0000' } });
  }
  assert.equal(sheet.getColumn('A').equivalentTo(sheet.getColumn('B')), true);
}

let transfers = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await save(Writer, streaming);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      checkSaved(copy);
      const secondSave = await copy.xlsx.writeBuffer();
      for (const Next of libraries) checkSaved(await new Next.Workbook().xlsx.load(secondSave));
      transfers++;
    }
  }
}
console.log(
  `Verified column equivalence across ${transfers} document and streaming transfers and ${transfers * libraries.length} second reads`,
);
