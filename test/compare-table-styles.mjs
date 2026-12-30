#!/usr/bin/env node
// Compare live table column styles and filter button defaults.
// Usage: node test/compare-table-styles.mjs /tmp/excelts-reference [--reference]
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

function create(Lib, filterButton) {
  const workbook = new Lib.Workbook();
  const sheet = workbook.addWorksheet('Inventory');
  const column = { name: 'Product', style: { font: { bold: false, color: { argb: 'FFFF0000' } } } };
  if (filterButton !== 'omitted') column.filterButton = filterButton;
  const table = sheet.addTable({
    name: 'Stock',
    ref: 'A1',
    headerRow: true,
    totalsRow: true,
    columns: [column, { name: 'Qty', totalsRowFunction: 'sum' }],
    rows: [['Pen', 2]],
  });
  return { workbook, sheet, table, column };
}

function inspectLive({ sheet, table, column }) {
  const handle = table.getColumn(0);
  assert.equal(handle.style, column.style, 'style getter preserves caller object identity');
  assert.equal(handle.style.font, column.style.font, 'font identity is shared');
  assert.equal(handle.style.font.color, column.style.font.color, 'nested color identity is shared');
  table.commit();
  const header = sheet.getCell('A1');
  const body = sheet.getCell('A2');
  const total = sheet.getCell('A3');
  for (const cell of [header, body, total]) {
    assert.equal(cell.font, column.style.font);
    assert.equal(cell.font.color, column.style.font.color);
  }
  column.style.font.bold = true;
  column.style.font.color.argb = 'FF00AA00';
  for (const cell of [header, body, total]) {
    assert.equal(cell.font.bold, true);
    assert.equal(cell.font.color.argb, 'FF00AA00');
  }
  table.name = 'RenamedStock';
  table.commit();
  table.addRow(['Notebook', 3]);
  table.commit();
  assert.equal(handle.style, column.style);
  assert.equal(sheet.getCell('A3').value, 'Notebook');
  assert.equal(sheet.getCell('A4').value, 'Total');
  handle.style.font.italic = true;
  sheet.getCell('A3').font.color.argb = 'FF118855';
  for (const n of [1, 2, 3, 4]) {
    const cell = sheet.getCell(n, 1);
    assert.equal(cell.font, column.style.font);
    assert.equal(cell.font.color, column.style.font.color);
    assert.equal(cell.font.color.argb, 'FF118855');
    assert.equal(cell.font.italic, true);
    assert.equal(cell.font.bold, true);
  }
}

function assertLoaded(sheet, expectedFilterButton) {
  const table = sheet.getTable('RenamedStock');
  assert.ok(table);
  assert.equal(table.getColumn(0).filterButton, expectedFilterButton);
  assert.equal(sheet.getCell('A3').value, 'Notebook');
  assert.equal(sheet.getCell('A4').value, 'Total');
  for (const n of [1, 2, 3, 4]) {
    const font = sheet.getCell(n, 1).font;
    assert.equal(font.bold, true);
    assert.equal(font.italic, true);
    assert.equal(font.color.argb, 'FF118855');
  }
}

for (const filterButton of ['omitted', true, false]) {
  for (const Writer of libraries) {
    const state = create(Writer, filterButton);
    const expected = filterButton === 'omitted' ? undefined : filterButton;
    assert.equal(state.table.getColumn(0).filterButton, expected);
    inspectLive(state);
    assert.equal(state.table.getColumn(0).filterButton, expected);
    const bytes = await state.workbook.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      assertLoaded(copy.getWorksheet('Inventory'), expected ?? false);
    }
  }
}
console.log(
  `Verified live table styles, row formatting and filter buttons across ${libraries.length ** 2 * 3} XLSX writer-reader cases`,
);
