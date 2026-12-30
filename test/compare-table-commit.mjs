#!/usr/bin/env node
// Paired probe for direct worksheet edits followed by a no-op table commit.
// Usage: node test/compare-table-commit.mjs /tmp/excelts-reference [--reference]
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

function createWorkbook(Lib) {
  const workbook = new Lib.Workbook();
  const sheet = workbook.addWorksheet('Inventory');
  const table = sheet.addTable({
    name: 'Stock',
    ref: 'A1',
    headerRow: true,
    totalsRow: true,
    columns: [{ name: 'Product' }, { name: 'Qty', totalsRowFunction: 'sum' }],
    rows: [['Pen', 2]],
  });
  return { workbook, table };
}

function editAndCommit(workbook, table) {
  const sheet = workbook.getWorksheet('Inventory');
  sheet.getCell('B2').value = 42;
  sheet.getCell('B3').value = { formula: 'B2*2', result: 84 };
  table.commit();
}

function assertEdits(workbook, context) {
  const sheet = workbook.getWorksheet('Inventory');
  assert.equal(sheet.getCell('B2').value, 42, `${context}: B2 value`);
  assert.deepEqual(
    sheet.getCell('B3').value,
    { formula: 'B2*2', result: 84 },
    `${context}: B3 formula`,
  );
}

async function verifyTransfers(bytes, context) {
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assertEdits(copy, `${context}, read by ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`);
  }
}

for (const Writer of libraries) {
  const label = Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS';
  const { workbook, table } = createWorkbook(Writer);
  const original = await workbook.xlsx.writeBuffer();
  editAndCommit(workbook, table);
  assertEdits(workbook, `${label} new table immediately`);
  const newBytes = await workbook.xlsx.writeBuffer();
  await verifyTransfers(newBytes, `${label} new table transfer`);

  const reloaded = await new Writer.Workbook().xlsx.load(original);
  assert.equal(reloaded.getWorksheet('Inventory').getCell('B2').value, 2);
  const reloadedTable = reloaded.getWorksheet('Inventory').getTable('Stock');
  editAndCommit(reloaded, reloadedTable);
  assertEdits(reloaded, `${label} reloaded table immediately`);
  const reloadedBytes = await reloaded.xlsx.writeBuffer();
  await verifyTransfers(reloadedBytes, `${label} reloaded table transfer`);
}

console.log(`Verified no-op table commits through ${libraries.length ** 2} reader/writer pairs`);
