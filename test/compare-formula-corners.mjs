#!/usr/bin/env node
// Compare shared and array formula range normalization and round trips.
// Usage: node test/compare-formula-corners.mjs /tmp/excelts-reference [--reference]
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

const cases = [
  { name: 'reversed', input: 'C5:A3', ref: 'A3:C5' },
  { name: 'crossed', input: 'C3:A5', ref: 'A3:C5' },
  { name: 'opposite-crossed', input: 'A5:C3', ref: 'A3:C5' },
  { name: 'absolute-reversed', input: '$C$5:$A$3', ref: 'A3:C5' },
];
const rows = 3;
const cols = 3;
const results = Array.from({ length: rows * cols }, (_, index) => index + 1);

// ExcelJS preserves its input spelling until ExcelTS has written or read the group.
function assertFormulaSheet(sheet, c, mode, ...path) {
  const expectedRange = path.includes(ExcelTS) ? c.ref : c.input;
  const master = sheet.getCell('A3');
  const masterValue = master.value;
  assert.equal(masterValue.formula, 'B2+1', `${c.name} ${mode} master formula`);
  assert.equal(masterValue.result, 1, `${c.name} ${mode} master cache`);
  assert.equal(masterValue.shareType, mode, `${c.name} ${mode} master type`);
  assert.equal(masterValue.ref, expectedRange, `${c.name} ${mode} location`);

  let index = 0;
  for (let row = 3; row <= 5; row++) {
    for (let col = 1; col <= 3; col++) {
      const cell = sheet.getCell(row, col);
      if (index === 0 || mode === 'shared')
        assert.equal(cell.result, results[index], `${c.name} ${mode} ${cell.address} cache`);
      if (index > 0) {
        if (mode === 'shared') {
          const translated = `${String.fromCharCode(65 + col)}${row - 1}+1`;
          assert.equal(cell.formula, translated, `${c.name} shared ${cell.address} formula`);
          assert.equal(cell.value.sharedFormula, 'A3', `${c.name} shared ${cell.address} master`);
        } else {
          assert.equal(cell.value, results[index], `${c.name} array ${cell.address} scalar`);
        }
      }
      index++;
    }
  }
}

function makeBook(Lib) {
  const book = new Lib.Workbook();
  for (const c of cases) {
    for (const mode of ['shared', 'array']) {
      const sheet = book.addWorksheet(`${mode}-${c.name}`);
      const calls = [];
      sheet.fillFormula(
        c.input,
        'B2+1',
        (row, col) => {
          calls.push([row, col]);
          return calls.length;
        },
        mode,
      );
      assert.deepEqual(
        calls,
        [3, 4, 5].flatMap((row) => [1, 2, 3].map((col) => [row, col])),
      );
      assertFormulaSheet(sheet, c, mode, Lib);
    }
  }
  return book;
}

for (const Writer of libraries) {
  const bytes = await makeBook(Writer).xlsx.writeBuffer();
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    for (const c of cases)
      for (const mode of ['shared', 'array'])
        assertFormulaSheet(loaded.getWorksheet(`${mode}-${c.name}`), c, mode, Writer, Reader);
    const secondBytes = await loaded.xlsx.writeBuffer();
    for (const Next of libraries) {
      const secondRead = await new Next.Workbook().xlsx.load(secondBytes);
      for (const c of cases)
        for (const mode of ['shared', 'array'])
          assertFormulaSheet(
            secondRead.getWorksheet(`${mode}-${c.name}`),
            c,
            mode,
            Writer,
            Reader,
            Next,
          );
    }
  }
}

console.log(
  `Verified ${cases.length} formula range forms across shared and array groups, ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves`,
);
