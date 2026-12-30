#!/usr/bin/env node
// Compare worksheet table registration and live column handles.
// Usage: node test/compare-table-handles.mjs /tmp/excelts-reference [--reference]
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

function create(Lib) {
  const workbook = new Lib.Workbook();
  const sheet = workbook.addWorksheet('Inventory');
  const registry = sheet.tables;
  const table = sheet.addTable({
    name: 'Stock',
    ref: 'A1',
    columns: [{ name: 'Product' }, { name: 'Qty' }, { name: 'Price' }],
    rows: [['Pen', 2, 1.5]],
  });
  assert.equal(registry.Stock, table);
  return { workbook, sheet, table };
}

function inspectHandles(sheet, table) {
  assert.equal(sheet.tables.Stock, table);
  assert.equal(table.table, table.model);
  const first = table.getColumn(0);
  const again = table.getColumn(0);
  const held = table.getColumn(1);
  assert.notEqual(first, again, 'each lookup creates a distinct handle');
  assert.equal(first.table, table);
  assert.equal(first.column, table.model.columns[0]);
  assert.equal(first.index, 0);
  assert.equal(held.column, table.model.columns[1]);
  held.name = 'Units';
  assert.equal(table.getColumn(1).name, 'Units');
  table.addColumn({ name: 'Note' }, ['boxed'], 1);
  assert.equal(held.index, 1, 'held handle keeps its original index after insertion');
  held.name = 'Count';
  assert.deepEqual(
    table.model.columns.map((column) => column.name),
    ['Product', 'Note', 'Count', 'Price'],
  );
  assert.equal(table.model.columns[2], held.column);
  assert.deepEqual(Object.keys(sheet.tables), ['Stock']);
  table.name = 'RenamedStock';
  table.commit();
  assert.equal(sheet.getCell('C1').value, 'Count');
  assert.equal(sheet.getCell('C2').value, 2);
  assert.equal(table.name, 'RenamedStock');
  assert.equal(table.displayName, 'RenamedStock');
  assert.deepEqual(Object.keys(sheet.tables), ['Stock'], 'rename leaves the original registry key');
  assert.equal(sheet.getTable('Stock'), table);
  assert.equal(sheet.getTable('RenamedStock'), undefined);
}

function assertLoaded(sheet) {
  const table = sheet.getTable('RenamedStock');
  assert.ok(table);
  assert.equal(sheet.tables.RenamedStock, table);
  assert.equal(table.table, table.model);
  assert.deepEqual(
    table.model.columns.map((column) => column.name),
    ['Product', 'Note', 'Count', 'Price'],
  );
  assert.equal(sheet.getCell('B2').value, 'boxed');
  assert.equal(sheet.getCell('C1').value, 'Count');
  assert.equal(sheet.getCell('C2').value, 2);
  const handle = table.getColumn(2);
  assert.equal(handle.table, table);
  assert.equal(handle.column, table.model.columns[2]);
  assert.equal(handle.index, 2);
  sheet.removeTable('RenamedStock');
  assert.deepEqual(Object.keys(sheet.tables), []);
  assert.equal(sheet.getTable('RenamedStock'), undefined);
}

for (const Writer of libraries) {
  const { workbook, sheet, table } = create(Writer);
  inspectHandles(sheet, table);
  const bytes = await workbook.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assertLoaded(copy.getWorksheet('Inventory'));
  }
}
console.log(
  `Verified table registration and column handles across ${libraries.length ** 2} XLSX writer-reader pairs`,
);
