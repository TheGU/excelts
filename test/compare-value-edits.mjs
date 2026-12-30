#!/usr/bin/env node
// Compare editable formula, shared formula, hyperlink and error value records.
// Usage: node test/compare-value-edits.mjs /tmp/excelts-reference [--reference]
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

function assertDetached(cell, value, label, field) {
  const first = cell.value;
  const second = cell.value;
  assert.notEqual(first, value, `${label} getter detaches from assigned record`);
  assert.notEqual(first, second, `${label} getter makes a fresh copy`);
  const original = first[field];
  first[field] = 'detached';
  assert.equal(cell.value[field], original, `${label} detached edits are ignored`);
  first[field] = 'reassigned';
  cell.value = first;
  assert.equal(cell.value[field], 'reassigned', `${label} reassignment applies edits`);
}

function createRecords(sheet) {
  const error = { error: '#N/A' };
  const formula = { formula: '1+1', result: 'cached' };
  const shared = { sharedFormula: 'B1', result: 'shared cached' };
  const hyperlink = { text: 'Site', hyperlink: 'https://example.com', tooltip: 'Initial tip' };
  sheet.getCell('A1').value = error;
  sheet.getCell('H1').value = formula;
  sheet.getCell('B1').value = {
    formula: '1+1',
    result: 'master',
    shareType: 'shared',
    ref: 'B1:C1',
  };
  sheet.getCell('C1').value = shared;
  sheet.getCell('D1').value = hyperlink;
  assert.equal(sheet.getCell('A1').value, error, 'assigned error identity is retained');
  assert.equal(sheet.getCell('B1').value.formula, '1+1');
  assert.equal(sheet.getCell('C1').value.sharedFormula, shared.sharedFormula);
  assert.equal(sheet.getCell('D1').value.hyperlink, hyperlink.hyperlink);
  assertDetached(sheet.getCell('H1'), formula, 'formula', 'result');
  assertDetached(sheet.getCell('C1'), shared, 'shared formula', 'result');
  assertDetached(sheet.getCell('D1'), hyperlink, 'hyperlink', 'tooltip');
  return error;
}

async function write(Lib, streaming) {
  const book = streaming ? new Lib.stream.xlsx.WorkbookWriter() : new Lib.Workbook();
  const sheet = book.addWorksheet('Values');
  const direct = createRecords(sheet);
  direct.error = '#NAME?';
  // Cached errors remain the caller's live object, even when nested in a formula.
  const cachedError = { error: '#DIV/0!' };
  const cachedFormula = { formula: '1/0', result: cachedError };
  sheet.getCell('E1').value = cachedFormula;
  assert.equal(sheet.getCell('E1').value.result, cachedError);
  cachedError.error = '#N/A';
  assert.equal(sheet.getCell('E1').value.result.error, '#N/A');
  // ExcelJS preserves truthy cached values and hyperlink fields through transfer.
  const formula = sheet.getCell('H1').value;
  formula.result = 'edited cached';
  sheet.getCell('H1').value = formula;
  const shared = sheet.getCell('C1').value;
  shared.result = 'edited shared';
  sheet.getCell('C1').value = shared;
  const hyperlink = sheet.getCell('D1').value;
  hyperlink.text = 'Edited site';
  hyperlink.tooltip = 'Edited tip';
  sheet.getCell('D1').value = hyperlink;
  assert.equal(sheet.getCell('D1').value.tooltip, 'Edited tip');
  sheet.getCell('F1').value = { formula: '1+1', result: 2 };
  sheet.getCell('G1').value = { formula: '1=1', result: true };
  if (!streaming) return book.xlsx.writeBuffer();
  sheet.commit();
  direct.error = '#NUM!';
  cachedError.error = '#REF!';
  await book.commit();
  return book.stream.read();
}

function inspect(sheet) {
  assert.equal(sheet.getCell('A1').value.error, '#NAME?');
  assert.deepEqual(sheet.getCell('H1').value, { formula: '1+1', result: 'edited cached' });
  assert.deepEqual(sheet.getCell('C1').value, { sharedFormula: 'B1', result: 'edited shared' });
  assert.equal(sheet.getCell('D1').value.text, 'Edited site');
  assert.equal(sheet.getCell('D1').value.hyperlink, 'https://example.com');
  assert.deepEqual(sheet.getCell('E1').value.result, { error: '#N/A' });
  assert.equal(sheet.getCell('F1').value.result, 2);
  assert.equal(sheet.getCell('G1').value.result, true);
}

for (const Lib of libraries) {
  const sheet = new Lib.Workbook().addWorksheet();
  const error = { error: '#N/A' };
  sheet.getColumn(1).values = [error, { formula: 'NA()', result: error }];
  sheet.fillFormula('B1:B2', 'NA()', [error, error]);
  assert.equal(sheet.getCell('A1').value, error);
  for (const address of ['A2', 'B1', 'B2']) assert.equal(sheet.getCell(address).result, error);
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const sheet = loaded.getWorksheet('Values');
      inspect(sheet);
      // Edits made after load also survive another document save and load.
      const formula = sheet.getCell('H1').value;
      formula.result = 'second save';
      sheet.getCell('H1').value = formula;
      const hyperlink = sheet.getCell('D1').value;
      hyperlink.tooltip = 'second tip';
      hyperlink.hyperlink = 'https://example.org/next';
      sheet.getCell('E1').result.error = '#REF!';
      sheet.getCell('A1').value.error = '#NUM!';
      sheet.getCell('D1').value = hyperlink;
      const second = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        const reloaded = (await new Next.Workbook().xlsx.load(second)).getWorksheet('Values');
        assert.equal(reloaded.getCell('H1').value.result, 'second save');
        assert.equal(reloaded.getCell('D1').value.text, 'Edited site');
        assert.equal(reloaded.getCell('D1').hyperlink, 'https://example.org/next');
        assert.equal(reloaded.getCell('A1').value.error, '#NUM!');
        assert.equal(reloaded.getCell('E1').value.result.error, '#REF!');
      }
    }
  }
}

console.log(
  `Verified value edits across ${libraries.length ** 2 * 2} writer-reader cases and ${libraries.length ** 3 * 2} second saves`,
);
