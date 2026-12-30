#!/usr/bin/env node
// Compare zero-based and one-based Column.values assignments.
// Usage: node test/compare-column-values.mjs /tmp/excelts-reference [--reference]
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

function snapshot(sheet) {
  const addresses = ['A1', 'A2', 'A3', 'A4', 'A5', 'C1', 'C2', 'C3', 'C4', 'C5'];
  return {
    rowCount: sheet.rowCount,
    allocated: Array.from({ length: 5 }, (_, index) => {
      const row = sheet.findRow(index + 1);
      return [index + 1, row?.cellCount];
    }),
    cells: addresses.map((address) => {
      const match = /^([A-Z]+)(\d+)$/.exec(address);
      const cell = sheet.findCell(Number(match[2]), match[1].charCodeAt(0) - 64);
      return [address, cell?.value ?? null, cell?.type ?? null];
    }),
  };
}

function exercise(Writer) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Values');

  // Zero-based values target rows 1 onward. Explicit undefined clears a prior
  // value, while an absent slot leaves it intact; null is an explicit blank.
  for (let row = 1; row <= 3; row++) sheet.getCell(`A${row}`).value = `old${row}`;
  const zeroBased = [undefined, , 'changed', null, undefined];
  sheet.getColumn(1).values = zeroBased;

  // A missing first slot preserves the one-based offset. Exercise an existing
  // value, a gap, null, and explicit undefined on both existing and new rows.
  sheet.getCell('C1').value = 'keep1';
  sheet.getCell('C2').value = 'old2';
  sheet.getCell('C3').value = 'old3';
  const oneBased = [, undefined, , null, 'new4', undefined];
  sheet.getColumn(3).values = oneBased;

  return { book, result: snapshot(sheet) };
}

const reference = exercise(ExcelJS);
const referenceBytes = await reference.book.xlsx.writeBuffer();
const referenceReadback = await new ExcelJS.Workbook().xlsx.load(referenceBytes);
const referenceExpected = snapshot(referenceReadback.getWorksheet('Values'));
const referenceSecondBytes = await referenceReadback.xlsx.writeBuffer();
const referenceSecondReadback = await new ExcelJS.Workbook().xlsx.load(referenceSecondBytes);
const referenceSecondExpected = snapshot(referenceSecondReadback.getWorksheet('Values'));
assert.equal(referenceExpected.rowCount, reference.result.rowCount);
assert.equal(referenceSecondExpected.rowCount, 4);
assert.deepEqual(
  reference.result.cells.slice(0, 5).map(([, value]) => value),
  [null, 'old2', 'changed', null, null],
);
assert.deepEqual(
  reference.result.cells.slice(5).map(([, value]) => value),
  [null, 'old2', null, 'new4', null],
);
assert.equal(reference.result.rowCount, 5);

for (const Writer of libraries) {
  const { book, result } = exercise(Writer);
  assert.deepEqual(
    result,
    reference.result,
    `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} live values and allocation`,
  );
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const copied = copy.getWorksheet('Values');
    assert.deepEqual(
      snapshot(copied),
      referenceExpected,
      `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} writer to ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'} reader`,
    );
    const saved = await copy.xlsx.writeBuffer();
    for (const SecondReader of libraries) {
      const again = await new SecondReader.Workbook().xlsx.load(saved);
      assert.deepEqual(
        snapshot(again.getWorksheet('Values')),
        referenceSecondExpected,
        'second save/read transfer',
      );
    }
  }
}

console.log(
  `Verified Column.values across ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves.`,
);
