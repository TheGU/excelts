#!/usr/bin/env node
// Compare shared formula models before and after ExcelJS 4.4.0 writes XLSX.
// Usage: node test/compare-model-written-formulas.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');

function sourceBook() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('C3').value = { formula: 'A3+1', result: 0 };
  sheet.getCell('E4').value = { sharedFormula: 'C3', result: false };
  // A second sparse group exercises row and column extents independently.
  sheet.getCell('H2').value = { formula: 'G2*2', result: 4 };
  sheet.getCell('J5').value = { sharedFormula: 'H2', result: 10 };
  return book;
}

function formula(cell) {
  const v = cell.model;
  if (v?.formula) return [v.formula, v.result, v.shareType ?? null, rangeLabel(v)];
  if (v?.sharedFormula) return [v.sharedFormula, v.result];
  return null;
}
function rangeLabel(model) {
  return model.ref ?? model.range?.range ?? null;
}
function check(book, label, ranged) {
  const sheet = book.getWorksheet('Data');
  assert.deepEqual(
    formula(sheet.getCell('C3')),
    ['A3+1', 0, ranged ? 'shared' : null, ranged ? 'C3:E4' : null],
    `${label} C3`,
  );
  assert.deepEqual(formula(sheet.getCell('E4')), ['C3', false], `${label} E4`);
  assert.deepEqual(
    formula(sheet.getCell('H2')),
    ['G2*2', 4, ranged ? 'shared' : null, ranged ? 'H2:J5' : null],
    `${label} H2`,
  );
  assert.deepEqual(formula(sheet.getCell('J5')), ['H2', 10], `${label} J5`);
}
function setModel(book, model, mode) {
  if (mode === 'workbook') book.model = structuredClone(model);
  else book.addWorksheet('Data').model = structuredClone(model.worksheets[0]);
}

const original = sourceBook();
const originalSheet = original.getWorksheet('Data');
const fresh = structuredClone(original.model);
const bytes = await original.xlsx.writeBuffer();
const written = structuredClone(original.model);
assert.deepEqual(rangeLabel(originalSheet.getCell('C3').model), 'C3:E4');
assert.deepEqual(rangeLabel(originalSheet.getCell('H2').model), 'H2:J5');
assert.equal(originalSheet.getCell('C3').model.ref, undefined);
assert.equal(originalSheet.getCell('C3').model.si, 0);
assert.equal(originalSheet.getCell('E4').model.result, false);
// ExcelJS's live formula getter drops falsy caches; its exported model keeps them.
assert.equal(originalSheet.getCell('E4').value.result, undefined);
const loadedExcelJS = await new ExcelJS.Workbook().xlsx.load(bytes);
const loadedExcelTS = await new ExcelTS.Workbook().xlsx.load(bytes);
check(original, 'ExcelJS written source', true);
check(loadedExcelJS, 'ExcelJS loaded', true);
check(loadedExcelTS, 'ExcelTS loaded', true);
for (const loaded of [loadedExcelJS, loadedExcelTS]) {
  for (const Reader of [ExcelJS, ExcelTS])
    check(
      await new Reader.Workbook().xlsx.load(await loaded.xlsx.writeBuffer()),
      `${Reader.name} second read`,
      true,
    );
}

function checkEdited(book, label) {
  const sheet = book.getWorksheet('Data');
  assert.equal(sheet.getCell('C3').model.ref, 'C3:E5', label);
  assert.equal(sheet.getCell('H2').model.ref, 'H2:J6', label);
  assert.equal(sheet.getCell('C3').model.result, 0, label);
  assert.deepEqual(formula(sheet.getCell('E4')), ['C3', false], label);
  assert.equal(sheet.getCell('C5').formula, 'A5+1', label);
  assert.equal(sheet.getCell('H6').formula, 'G6*2', label);
}

let transfers = 0,
  secondReads = 0;
for (const [stage, model] of [
  ['fresh', fresh],
  ['written', written],
  ['loaded', loadedExcelJS.model],
]) {
  for (const mode of ['workbook', 'worksheet']) {
    const copy = new ExcelTS.Workbook();
    setModel(copy, model, mode);
    const label = `${mode} ${stage}`;
    check(copy, label, stage === 'loaded');
    const sheet = copy.getWorksheet('Data');
    sheet.getCell('C5').value = { sharedFormula: 'C3', result: 2 };
    transfers++;
    if (stage === 'loaded') {
      await assert.rejects(copy.xlsx.writeBuffer(), /outside its declared range/);
      continue;
    }
    sheet.getCell('E5').value = { sharedFormula: 'C3', result: 2 };
    sheet.getCell('H6').value = { sharedFormula: 'H2', result: 12 };
    const output = await copy.xlsx.writeBuffer();
    for (const Reader of [ExcelJS, ExcelTS]) {
      const read = await new Reader.Workbook().xlsx.load(output);
      checkEdited(read, label);
      const second = await read.xlsx.writeBuffer();
      for (const Other of [ExcelJS, ExcelTS]) {
        checkEdited(await new Other.Workbook().xlsx.load(second), label);
        secondReads++;
      }
    }
  }
}

// ExcelJS keeps its live range object after the first write and expands on the next.
originalSheet.getCell('C5').value = { sharedFormula: 'C3', result: 2 };
await original.xlsx.writeBuffer();
assert.equal(rangeLabel(originalSheet.getCell('C3').model), 'C3:E5');
console.log(
  `Verified ${transfers} shared formula model imports and ${secondReads} second reads after edits.`,
);
