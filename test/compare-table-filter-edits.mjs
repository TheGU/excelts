#!/usr/bin/env node
// Compare filter button commits while worksheet cells have pending edits.
// Usage: node test/compare-table-filter-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelTS = referenceOnly ? undefined : await import('excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function create(Lib, filterButton) {
  const workbook = new Lib.Workbook();
  const sheet = workbook.addWorksheet('Inventory');
  const table = sheet.addTable({
    name: 'Stock',
    ref: 'A1',
    columns: [{ name: 'Qty', filterButton }],
    rows: [[3], [{ formula: '1+1', result: 2 }]],
  });
  return { workbook, sheet, table };
}

function editCells(sheet) {
  sheet.getCell('A2').value = 42;
  sheet.getCell('A3').value = { formula: 'A2*2', result: 84 };
}

function assertCells(sheet, label) {
  assert.equal(sheet.getCell('A2').value, 42, `${label}: direct edit`);
  assert.deepEqual(
    sheet.getCell('A3').value,
    { formula: 'A2*2', result: 84 },
    `${label}: formula cache`,
  );
}

function assertButton(book, expected, label) {
  assert.equal(
    book.getWorksheet('Inventory').getTable('Stock').getColumn(0).filterButton,
    expected,
    label,
  );
}

async function roundTrip(bytes, expected, label) {
  for (const Reader of libraries) {
    const book = await new Reader.Workbook().xlsx.load(bytes);
    assertCells(
      book.getWorksheet('Inventory'),
      `${label}: ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'} read`,
    );
    assertButton(book, expected, `${label}: filter button`);
    transfers++;
    const second = await book.xlsx.writeBuffer();
    for (const SecondReader of libraries) {
      const copy = await new SecondReader.Workbook().xlsx.load(second);
      assertCells(copy.getWorksheet('Inventory'), `${label}: second read`);
      assertButton(copy, expected, `${label}: second read filter button`);
      secondReads++;
    }
  }
}

let transfers = 0;
let secondReads = 0;
for (const initial of [false, true]) {
  const desired = !initial;
  for (const source of ['fresh', 'imported']) {
    for (const Writer of libraries) {
      let { workbook, sheet, table } = create(Writer, initial);
      if (source === 'imported') {
        const original = await workbook.xlsx.writeBuffer();
        workbook = await new Writer.Workbook().xlsx.load(original);
        sheet = workbook.getWorksheet('Inventory');
        table = sheet.getTable('Stock');
      }
      const label = `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} ${source} ${initial} to ${desired}`;
      editCells(sheet);
      table.getColumn(0).filterButton = desired;

      // A metadata edit is observable before commit and must retain pending cells.
      const pending = await workbook.xlsx.writeBuffer();
      await roundTrip(pending, desired, `${label}: before commit`);
      assertCells(sheet, `${label}: live before commit`);

      table.commit();
      assertCells(sheet, `${label}: live after commit`);
      const committed = await workbook.xlsx.writeBuffer();
      await roundTrip(committed, desired, `${label}: after commit`);
    }
  }
}

console.log(`Verified ${transfers} table transfers and ${secondReads} second reads`);
