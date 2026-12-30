#!/usr/bin/env node
// Compare mutable data validation rules across document and streaming transfers.
// Usage: node test/compare-validation-edits.mjs /tmp/excelts-reference [--reference]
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

const rule = () => ({
  type: 'whole',
  operator: 'between',
  formulae: [1, 10],
  showInputMessage: true,
  prompt: 'Initial prompt',
});

function create(Writer, streaming) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  const sheet = book.addWorksheet('Rules');
  const shared = rule();
  sheet.getCell('A1').dataValidation = shared;
  assert.equal(sheet.dataValidations.add('C2', shared), shared);
  assert.equal(sheet.dataValidations.find('A1'), shared);
  assert.equal(sheet.dataValidations.find('C2'), shared);
  assert.equal(sheet.getCell('A1').dataValidation, shared);
  assert.equal(sheet.getCell('C2').dataValidation, shared);
  assert.equal(sheet.dataValidations.model.A1, shared);
  assert.equal(sheet.dataValidations.model.C2, shared);
  sheet.getCell('A1').dataValidation.prompt = 'Edited prompt';
  sheet.dataValidations.find('C2').formulae[1] = 12;
  return { book, sheet, shared, streaming };
}

async function write(state) {
  if (!state.streaming) return state.book.xlsx.writeBuffer();
  state.sheet.addRow(['snapshot']).commit();
  state.sheet.commit();
  state.shared.prompt = 'Too late';
  state.shared.formulae[1] = 99;
  await state.book.commit();
  return state.book.stream.read();
}

function check(sheet) {
  for (const address of ['A1', 'C2']) {
    const value = sheet.getCell(address).dataValidation;
    assert.equal(value.type, 'whole');
    assert.equal(value.operator, 'between');
    assert.deepEqual(value.formulae, [1, 12]);
    assert.equal(value.prompt, 'Edited prompt');
  }
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(create(Writer, streaming));
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      check(copy.getWorksheet('Rules'));
      const loaded = copy.getWorksheet('Rules').getCell('A1').dataValidation;
      loaded.prompt = 'Edited after load';
      loaded.formulae[1] = 15;
      const savedAgain = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        const finalBook = await new SecondReader.Workbook().xlsx.load(savedAgain);
        const finalSheet = finalBook.getWorksheet('Rules');
        const value = finalSheet.getCell('A1').dataValidation;
        assert.equal(value.prompt, 'Edited after load');
        assert.deepEqual(value.formulae, [1, 15]);
        const other = finalSheet.getCell('C2').dataValidation;
        assert.equal(other.prompt, 'Edited prompt');
        assert.deepEqual(other.formulae, [1, 12]);
      }
    }
  }
}

console.log(
  `Verified shared validation edits across ${libraries.length ** 2 * 2} writer-reader cases and ${libraries.length ** 3 * 2} second saves`,
);
