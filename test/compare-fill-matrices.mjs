#!/usr/bin/env node
// Compare fillFormula matrix validation and cached result placement.
// Usage: node test/compare-fill-matrices.mjs /tmp/excelts-reference [--reference]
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

function snapshot(cell) {
  const value = cell.value;
  if (value && typeof value === 'object' && 'formula' in value)
    return {
      formula: value.formula,
      result: value.result ?? null,
      shareType: value.shareType ?? null,
    };
  if (value && typeof value === 'object' && 'sharedFormula' in value)
    return { sharedFormula: value.sharedFormula, result: cell.result ?? null };
  return value ?? null;
}

const validCases = [
  { name: 'short-flat', results: [1, 2], expected: [1, 2, null, null] },
  { name: 'ragged', results: [[11, 12], [13]], expected: [11, 12, 13, null] },
  { name: 'empty-inner', results: [[21, 22], [], [23]], expected: [21, 22, null, null] },
  { name: 'extra', results: [[31, 32], [33, 34], [35]], expected: [31, 32, 33, 34] },
];

function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  for (let i = 0; i < validCases.length; i++) {
    const col = 2 + i * 4;
    const c = validCases[i];
    sheet.fillFormula(
      `${sheet.getCell(2, col).address}:${sheet.getCell(3, col + 1).address}`,
      'A1+1',
      c.results,
    );
    sheet.fillFormula(
      `${sheet.getCell(2, col + 2).address}:${sheet.getCell(3, col + 3).address}`,
      'A1+1',
      c.results,
      'array',
    );
  }
  return book;
}

function expectedCase(c, master, array = false) {
  return c.expected.map((result, i) => {
    if (array)
      return i === 0 ? { formula: 'A1+1', result: result ?? null, shareType: 'array' } : result;
    if (i === 0) return { formula: 'A1+1', result, shareType: 'shared' };
    return { sharedFormula: master, result };
  });
}

function assertValid(sheet) {
  for (let i = 0; i < validCases.length; i++) {
    const c = validCases[i];
    const col = 2 + i * 4;
    const shared = Array.from({ length: 4 }, (_, j) =>
      snapshot(sheet.getCell(2 + Math.floor(j / 2), col + (j % 2))),
    );
    const array = Array.from({ length: 4 }, (_, j) =>
      snapshot(sheet.getCell(2 + Math.floor(j / 2), col + 2 + (j % 2))),
    );
    assert.deepEqual(
      shared,
      expectedCase(c, sheet.getCell(2, col).address),
      `${c.name} shared grid`,
    );
    assert.deepEqual(
      array,
      expectedCase(c, sheet.getCell(2, col + 2).address, true),
      `${c.name} array grid`,
    );
  }
}

for (const Lib of libraries) {
  const book = exercise(Lib);
  assertValid(book.getWorksheet('Data'));
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assertValid(copy.getWorksheet('Data'));
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries)
      assertValid((await new Next.Workbook().xlsx.load(saved)).getWorksheet('Data'));
  }
}

for (const Lib of libraries) {
  for (const mode of ['shared', 'array']) {
    for (const results of [[[1, 2]], [[1, 2], , [5]]]) {
      const book = new Lib.Workbook();
      const sheet = book.addWorksheet('Data');
      const range = 'B2:C3';
      for (const address of ['B2', 'C2', 'B3', 'C3'])
        sheet.getCell(address).value = `old-${address}`;
      assert.throws(() => sheet.fillFormula(range, 'A1+1', results, mode), TypeError);
      const after = ['B2', 'C2', 'B3', 'C3'].map((address) => snapshot(sheet.getCell(address)));
      if (Lib === ExcelTS) assert.deepEqual(after, ['old-B2', 'old-C2', 'old-B3', 'old-C3']);
      else
        assert.deepEqual(after, [
          { formula: 'A1+1', result: 1, shareType: mode },
          mode === 'array' ? 2 : { sharedFormula: 'B2', result: 2 },
          'old-B3',
          'old-C3',
        ]);
    }
  }
}

console.log(
  `Verified fillFormula matrix caches, four invalid shared/array cases, ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves`,
);
