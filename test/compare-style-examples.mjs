// ExcelJS 4.4.0 README, Styles, Number Formats, Fonts and Alignment.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from 'excelts';
import { addStyleExamples, alignments, currency } from './style-examples.mjs';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];

function check(book, writer, omitted = false) {
  const sheet = book.getWorksheet('Defaults');
  assert.equal(sheet.getCell('A1').numFmt, '0.00%');
  assert.equal(sheet.getCell('B1').font.name, 'Arial Black');
  assert.equal(sheet.getCell('B3').font.name, 'Arial Black');
  for (const address of ['A2', 'B2', 'C2']) {
    const font = sheet.getCell(address).font;
    assert.equal(font.name, 'Comic Sans MS');
    assert.equal(font.bold, true);
    assert.equal(font.family, 4);
    assert.equal(font.underline, 'double');
  }
  for (const n of [1, 2, 3]) assert.equal(sheet.getCell(n, 3).numFmt, currency);
  const numbers = book.getWorksheet('Numbers');
  assert.equal(numbers.getCell('A1').value, 1.6);
  assert.equal(numbers.getCell('A1').numFmt, '# ?/?');
  assert.equal(numbers.getCell('B1').value, 0.016);
  assert.equal(numbers.getCell('B1').numFmt, '0.00%');
  const fonts = book.getWorksheet('Fonts');
  const aligned = book.getWorksheet('Alignment');
  if (omitted) {
    for (const n of [1, 2, 3, 4]) assert.equal(fonts.getCell(n, 1).font, undefined);
    alignments.forEach((_, i) => assert.equal(aligned.getCell(1, i + 1).alignment, undefined));
  } else {
    assert.deepEqual(fonts.getCell('A1').font, {
      name: 'Comic Sans MS',
      family: 4,
      size: 16,
      underline: true,
      bold: true,
    });
    assert.deepEqual(fonts.getCell('A2').font, {
      name: 'Arial Black',
      color: { argb: 'FF00FF00' },
      family: 2,
      size: 14,
      italic: true,
    });
    assert.equal(fonts.getCell('A3').font.size, writer === ExcelJS ? 20 : 12);
    assert.deepEqual(fonts.getCell('A4').font, { vertAlign: 'superscript' });
    alignments.forEach((value, i) => assert.deepEqual(aligned.getCell(1, i + 1).alignment, value));
  }
  const edited = book.getWorksheet('Edits');
  assert.equal(edited.getCell('B2').font.name, 'Row');
  assert.equal(edited.getCell('B2').alignment.horizontal, 'right');
  assert.equal(edited.getCell('B2').numFmt, '0.000');
  assert.equal(edited.getCell('B3').font.name, 'Column');
}

for (const writer of libraries) {
  const sheet = new writer.Workbook().addWorksheet();
  const prior = sheet.getCell('B2');
  prior.value = 2;
  const row = sheet.getRow(2);
  const column = sheet.getColumn(2);
  const rowStyle = row.style,
    columnStyle = column.style;
  assert.equal(column.defn.style, columnStyle);
  rowStyle.font = { name: 'New' };
  columnStyle.numFmt = '0.00';
  assert.equal(prior.font, undefined);
  assert.equal(prior.numFmt, undefined);
  assert.equal(sheet.getCell('C2').font.name, 'New');
  assert.equal(sheet.getCell('B3').numFmt, '0.00');
  row.font = { name: 'Updated' };
  column.numFmt = '0.000';
  assert.equal(rowStyle, row.style);
  assert.equal(columnStyle, column.style);
  assert.equal(prior.font.name, 'Updated');
  assert.equal(prior.numFmt, '0.000');
  assert.equal(sheet.getCell('B3').numFmt, '0.00');
  sheet.getCell('A3').value = 3;
  column.numFmt = '0%';
  assert.equal(sheet.getCell('B3').numFmt, '0%');
  for (const streaming of [false, true]) {
    const book = streaming
      ? new writer.stream.xlsx.WorkbookWriter({ useStyles: true })
      : new writer.Workbook();
    addStyleExamples(book);
    check(book, writer);
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const reader of libraries) {
      const copy = await new reader.Workbook().xlsx.load(bytes);
      check(copy, writer, streaming && writer === ExcelJS);
    }
  }
}
console.log(
  'Checked four style examples, inherited defaults and eight document and streaming transfers',
);
