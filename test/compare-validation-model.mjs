#!/usr/bin/env node
// Compare structural edits to the validation address map across XLSX transfers.
// Usage: node test/compare-validation-model.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const rule = (n) => ({ type: 'whole', operator: 'equal', formulae: [n] });

function create(Writer, streaming) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  const sheet = book.addWorksheet('Rules');
  sheet.dataValidations.add('A1', rule(1));
  const held = sheet.dataValidations.model;
  assert.equal(held.A1.formulae[0], 1);
  sheet.dataValidations.add('B2', rule(2));
  assert.equal(held.B2.formulae[0], 2);
  assert.equal(sheet.dataValidations.find('B2').formulae[0], 2);
  held.C3 = rule(3);
  assert.equal(sheet.dataValidations.find('C3').formulae[0], 3);
  delete held.A1;
  assert.equal(sheet.dataValidations.find('A1'), undefined);
  sheet.dataValidations.add('D4', rule(4));
  sheet.dataValidations.remove('D4');
  assert.ok(Object.hasOwn(held, 'D4'));
  assert.equal(held.D4, undefined);
  const replacement = { E5: rule(5), D4: rule(4), A1: rule(1) };
  sheet.dataValidations.model = replacement;
  assert.equal(sheet.dataValidations.find('E5').formulae[0], 5);
  assert.equal(held.E5, undefined);
  held.F6 = rule(6);
  assert.equal(sheet.dataValidations.find('F6'), undefined);
  const active = sheet.dataValidations.model;
  assert.equal(active, sheet.dataValidations.model);
  delete active.A1;
  sheet.dataValidations.remove('D4');
  active.I9 = undefined;
  active.J10 = rule(10);
  return { book, sheet, streaming, active };
}

async function write({ book, sheet, streaming, active }) {
  if (!streaming) return book.xlsx.writeBuffer();
  sheet.addRow(['commit']).commit();
  sheet.commit();
  active.G7 = rule(7);
  delete active.J10;
  await book.commit();
  return book.stream.read();
}

async function check(Reader, bytes) {
  const book = await new Reader.Workbook().xlsx.load(bytes);
  const sheet = book.getWorksheet('Rules');
  const held = sheet.dataValidations.model;
  assert.deepEqual(held, { E5: rule(5), D4: { type: 'any' }, I9: { type: 'any' }, J10: rule(10) });
  for (const address of ['A1', 'B2', 'C3', 'F6', 'G7'])
    assert.equal(sheet.getCell(address).dataValidation, undefined, address);
  held.H8 = rule(8);
  delete held.E5;
  assert.equal(sheet.dataValidations.find('H8').formulae[0], 8);
  const savedAgain = await book.xlsx.writeBuffer();
  for (const Next of libraries) {
    const final = await new Next.Workbook().xlsx.load(savedAgain);
    assert.deepEqual(final.getWorksheet('Rules').dataValidations.model, {
      D4: { type: 'any' },
      I9: { type: 'any' },
      J10: rule(10),
      H8: rule(8),
    });
  }
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(create(Writer, streaming));
    for (const Reader of libraries) await check(Reader, bytes, streaming);
  }
}

console.log(
  `Verified validation map edits across ${libraries.length ** 2 * 2} writer-reader cases and ${libraries.length ** 3 * 2} second saves`,
);
