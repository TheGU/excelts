#!/usr/bin/env node
// Compare data validation range grouping across document and streaming exports.
// Usage: node test/compare-validation-ranges.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const imported = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = imported
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', imported.default],
    ]
  : [['ExcelJS', ExcelJS]];

const rule = () => ({ type: 'whole', operator: 'between', formulae: [1, 10], allowBlank: true });
const date = (year) => ({
  type: 'date',
  operator: 'equal',
  formulae: [new Date(`${year}-01-01T00:00:00.000Z`)],
});

function create(Writer, streaming) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  const sheet = book.addWorksheet('Ranges');
  const shared = rule();
  for (const address of ['A1', 'A2', 'B1', 'B2']) sheet.getCell(address).dataValidation = shared;
  sheet.getCell('C1').dataValidation = { ...shared, formulae: [...shared.formulae] };
  sheet.getCell('C4').dataValidation = rule();
  for (const [address, year] of [
    ['A5', 2020],
    ['A6', 2021],
    ['A7', 2022],
  ])
    sheet.getCell(address).dataValidation = date(year);
  return { book, sheet, streaming };
}

async function write(state) {
  if (!state.streaming) return state.book.xlsx.writeBuffer();
  state.sheet.addRow(['snapshot']).commit();
  state.sheet.commit();
  await state.book.commit();
  return state.book.stream.read();
}

function readDate(cell) {
  return cell.dataValidation.formulae[0].toISOString();
}
function check(sheet, edited, collapsedDates, label) {
  const upper = edited ? 20 : 10;
  for (const address of ['A1', 'A2', 'B1', 'B2'])
    assert.deepEqual(
      sheet.getCell(address).dataValidation.formulae,
      [1, upper],
      `${label}: ${address}`,
    );
  assert.deepEqual(sheet.getCell('C1').dataValidation.formulae, [1, 10]);
  assert.deepEqual(sheet.getCell('C4').dataValidation.formulae, [1, 10]);
  const dateValues = ['A5', 'A6', 'A7'].map((address) => readDate(sheet.getCell(address)));
  // A save by ExcelJS coalesces different dates. Neither reader can undo it.
  if (collapsedDates) assert.deepEqual(dateValues, Array(3).fill('2020-01-01T00:00:00.000Z'));
  else
    assert.deepEqual(
      dateValues,
      [2020, 2021, 2022].map((year) => `${year}-01-01T00:00:00.000Z`),
    );
}

let cases = 0;
for (const [writerName, Writer] of libraries)
  for (const streaming of [false, true]) {
    const bytes = await write(create(Writer, streaming));
    for (const [readerName, Reader] of libraries) {
      const label = `${writerName} ${streaming ? 'stream' : 'document'} -> ${readerName}`;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const sheet = loaded.getWorksheet('Ranges');
      const collapsed = writerName === 'ExcelJS';
      check(sheet, false, collapsed, label);
      sheet.getCell('A1').dataValidation.formulae[1] = 20;
      check(sheet, true, collapsed, label);
      const savedAgain = await loaded.xlsx.writeBuffer();
      for (const [secondName, SecondReader] of libraries) {
        const finalBook = await new SecondReader.Workbook().xlsx.load(savedAgain);
        check(
          finalBook.getWorksheet('Ranges'),
          true,
          collapsed || readerName === 'ExcelJS',
          `${label} -> ${secondName}`,
        );
        cases++;
      }
    }
  }
console.log(
  `Verified validation range grouping and edits across ${cases / libraries.length} transfers and ${cases} second saves.`,
);
