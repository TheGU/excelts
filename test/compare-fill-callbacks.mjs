#!/usr/bin/env node
// Compare fillFormula callback order, visibility and cached results.
// Usage: node test/compare-fill-callbacks.mjs /tmp/excelts-reference [--reference]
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

function cellSnapshot(cell) {
  const value = cell.value;
  if (value && typeof value === 'object' && 'formula' in value)
    return {
      formula: value.formula,
      result: value.result ?? null,
      shareType: value.shareType ?? null,
    };
  return value ?? null;
}

function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  for (const row of [2, 3, 5]) sheet.getCell(row, 2).value = `old-${row}`;
  const sharedCalls = [];
  sheet.fillFormula('B2:B5', 'A1+1', (row, col, ...extra) => {
    assert.deepEqual(extra, []);
    const current = sheet.findRow(row)?.findCell(col);
    assert.ok(current);
    const previous = sheet.getCell(row - 1, col);
    sharedCalls.push({
      row,
      col,
      previous: cellSnapshot(previous),
      current: cellSnapshot(current),
    });
    return (previous.result ?? 0) + 1;
  });

  for (let row = 2; row <= 5; row++) sheet.getCell(row, 4).value = `array-old-${row}`;
  const arrayCalls = [];
  sheet.fillFormula(
    'D2:D5',
    'C1+1',
    (row, col, ...extra) => {
      assert.deepEqual(extra, []);
      const current = sheet.findRow(row)?.findCell(col);
      assert.ok(current);
      arrayCalls.push({ row, col, current: cellSnapshot(current) });
      return row * 10;
    },
    'array',
  );

  const beforeSave = {
    sharedCalls,
    shared: Array.from({ length: 4 }, (_, i) => cellSnapshot(sheet.getCell(i + 2, 2))),
    arrayCalls,
    array: Array.from({ length: 4 }, (_, i) => cellSnapshot(sheet.getCell(i + 2, 4))),
    untouched: [sheet.getCell('A1').value ?? null, sheet.getCell('C1').value ?? null],
  };
  return { book, beforeSave };
}

const outputs = [];
for (const Lib of libraries) {
  const { book, beforeSave } = exercise(Lib);
  outputs.push(beforeSave);
  // The observations are the purpose of this comparison; keep them visible
  // while still requiring each implementation to preserve its own caches.
  assert.deepEqual(
    beforeSave.shared.map((cell) => cell.result),
    [1, 2, 3, 4],
  );
  assert.deepEqual(
    beforeSave.sharedCalls.map(({ row, col }) => [row, col]),
    [2, 3, 4, 5].map((row) => [row, 2]),
  );
  assert.deepEqual(
    beforeSave.sharedCalls.map(({ current }) => current),
    ['old-2', 'old-3', null, 'old-5'],
  );
  assert.deepEqual(
    beforeSave.sharedCalls.map(({ previous }) => previous?.result ?? previous),
    [null, 1, 2, 3],
  );
  assert.deepEqual(
    beforeSave.arrayCalls.map(({ row, col }) => [row, col]),
    [2, 3, 4, 5].map((row) => [row, 4]),
  );
  assert.deepEqual(
    beforeSave.arrayCalls.map(({ current }) => current),
    ['array-old-2', 'array-old-3', 'array-old-4', 'array-old-5'],
  );

  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const read = {
      shared: Array.from({ length: 4 }, (_, i) =>
        cellSnapshot(copy.getWorksheet('Data').getCell(i + 2, 2)),
      ),
      array: Array.from({ length: 4 }, (_, i) =>
        cellSnapshot(copy.getWorksheet('Data').getCell(i + 2, 4)),
      ),
    };
    assert.deepEqual(
      read.shared.map((cell) => cell.result),
      [1, 2, 3, 4],
    );
    assert.deepEqual(read.array, [{ formula: 'C1+1', result: 20, shareType: 'array' }, 30, 40, 50]);
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries) {
      const second = await new Next.Workbook().xlsx.load(saved);
      const nextSheet = second.getWorksheet('Data');
      assert.deepEqual(
        Array.from({ length: 4 }, (_, i) => cellSnapshot(nextSheet.getCell(i + 2, 2))).map(
          (cell) => cell.result,
        ),
        [1, 2, 3, 4],
      );
      assert.deepEqual(
        Array.from({ length: 4 }, (_, i) => cellSnapshot(nextSheet.getCell(i + 2, 4))),
        [{ formula: 'C1+1', result: 20, shareType: 'array' }, 30, 40, 50],
      );
    }
  }
}

if (libraries.length > 1) assert.deepEqual(outputs[1], outputs[0]);
console.log(
  `Verified fillFormula callback order, dependent caches, array results, ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves`,
);
