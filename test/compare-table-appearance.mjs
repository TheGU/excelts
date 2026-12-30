#!/usr/bin/env node
// Compare table appearance commits while worksheet cells have pending edits.
// Usage: node test/compare-table-appearance.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const flags = ['showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'];

function create(Lib, theme) {
  const workbook = new Lib.Workbook();
  const sheet = workbook.addWorksheet('Inventory');
  const options = {
    name: 'Stock',
    ref: 'A1',
    totalsRow: true,
    columns: [{ name: 'Qty', totalsRowFunction: 'sum' }],
    rows: [[2]],
  };
  if (theme !== 'default') options.style = { theme };
  const table = sheet.addTable(options);
  return { workbook, sheet, table };
}

function editVisibleCells(sheet) {
  sheet.getCell('A1').value = 'Edited header';
  sheet.getCell('A2').value = 41;
  sheet.getCell('A3').value = { formula: 'A2*2', result: 82 };
}

function assertVisibleCells(sheet, label) {
  assert.equal(sheet.getCell('A1').value, 'Edited header', `${label}: header`);
  assert.equal(sheet.getCell('A2').value, 41, `${label}: body`);
  assert.deepEqual(sheet.getCell('A3').value, { formula: 'A2*2', result: 82 }, `${label}: totals`);
}

function appearance(table) {
  return Object.fromEntries(flags.map((flag) => [flag, table[flag]]));
}

function check(book, expected, label) {
  const sheet = book.getWorksheet('Inventory');
  assertVisibleCells(sheet, label);
  const table = sheet.getTable('Stock');
  assert.deepEqual(appearance(table), expected.flags, label);
  assert.equal(table.model.style.theme, expected.theme, label);
}

async function roundTrip(bytes, expected, label) {
  for (const Reader of libraries) {
    const book = await new Reader.Workbook().xlsx.load(bytes);
    check(book, expected, label);
    const second = await book.xlsx.writeBuffer();
    for (const SecondReader of libraries) {
      check(await new SecondReader.Workbook().xlsx.load(second), expected, label + ' second read');
      secondReads++;
    }
  }
}

let transfers = 0,
  secondReads = 0;
for (const theme of ['default', null]) {
  for (const flag of flags) {
    for (const Writer of libraries) {
      const label = `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} ${theme} ${flag}`;
      const { workbook, sheet, table } = create(Writer, theme);
      editVisibleCells(sheet);
      table[flag] = true;
      table.commit();
      assertVisibleCells(sheet, `${label}: after appearance commit`);
      const expectedFlags = Object.fromEntries(flags.map((key) => [key, key === flag]));
      assert.deepEqual(appearance(table), expectedFlags);
      const bytes = await workbook.xlsx.writeBuffer();
      await roundTrip(
        bytes,
        { flags: expectedFlags, theme: theme === 'default' ? 'TableStyleMedium2' : null },
        label,
      );
      transfers += libraries.length;

      // A later layout change still flows through the normal table commit path.
      table.getColumn(0).name = 'Quantity';
      table.commit();
      assert.equal(sheet.getCell('A1').value, 'Quantity', `${label}: layout header`);
      const afterLayout = await workbook.xlsx.writeBuffer();
      for (const Reader of libraries) {
        const copy = await new Reader.Workbook().xlsx.load(afterLayout);
        assert.equal(copy.getWorksheet('Inventory').getCell('A1').value, 'Quantity');
        assert.equal(
          copy.getWorksheet('Inventory').getTable('Stock').getColumn(0).name,
          'Quantity',
        );
      }
    }
  }
}

console.log(
  `Verified ${transfers} appearance transfers, ${secondReads} second reads and ${transfers} layout transfers`,
);
