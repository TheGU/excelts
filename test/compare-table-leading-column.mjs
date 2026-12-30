#!/usr/bin/env node
// Compare moving table totals labels after inserting a leading column.
// Usage: node test/compare-table-leading-column.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function create(Lib, label) {
  const workbook = new Lib.Workbook();
  const sheet = workbook.addWorksheet('Report');
  const columns = [
    { name: 'Item', ...(label === undefined ? {} : { totalsRowLabel: label }) },
    { name: 'Amount', totalsRowFunction: 'sum', totalsRowResult: 12 },
  ];
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'A1',
    totalsRow: true,
    columns,
    rows: [['A', 12]],
  });
  return { workbook, sheet, table };
}

function insertLeading(sheet, table) {
  table.addColumn({ name: 'Region' }, ['X'], 0);
  table.commit();
  assert.deepEqual(
    table.model.columns.map((column) => column.name),
    ['Region', 'Item', 'Amount'],
  );
  assert.equal(sheet.getCell('A1').value, 'Region');
  assert.equal(sheet.getCell('A2').value, 'X');
  assert.equal(sheet.getCell('B1').value, 'Item');
  assert.equal(sheet.getCell('B2').value, 'A');
  assert.equal(sheet.getCell('C1').value, 'Amount');
  assert.equal(sheet.getCell('C2').value, 12);
  assert.equal(sheet.getCell('C3').formula, 'SUBTOTAL(109,Sales[Amount])');
  assert.equal(sheet.getCell('C3').result, 12);
  return table.model.columns.map((column) => column.totalsRowLabel ?? null);
}

function assertLabels(sheet, metadata, expectedMetadata, expectedCells, context) {
  assert.deepEqual(metadata, expectedMetadata, `${context}: definition labels`);
  assert.equal(sheet.getCell('A3').value, expectedCells[0], `${context}: inserted totals cell`);
  assert.equal(sheet.getCell('B3').value, expectedCells[1], `${context}: moved totals cell`);
  assert.equal(
    sheet.getCell('C3').formula,
    'SUBTOTAL(109,Sales[Amount])',
    `${context}: sum formula`,
  );
  assert.equal(sheet.getCell('C3').result, 12, `${context}: sum cache`);
}

for (const label of [undefined, 'Orders', 'Total']) {
  for (const Writer of libraries) {
    const writerName = Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS';
    const { workbook, sheet, table } = create(Writer, label);
    const metadata = insertLeading(sheet, table);
    // ExcelJS duplicates the implicit default in metadata and the inserted cell.
    // ExcelTS keeps that inserted default and preserves only an explicit moved label.
    const expectedMovedMetadata = label ?? 'Total';
    const expectedMetadata =
      Writer === ExcelJS ? ['Total', expectedMovedMetadata, null] : ['Total', label ?? null, null];
    const expectedCells = ['Total', Writer === ExcelJS ? null : (label ?? null)];
    assertLabels(
      sheet,
      metadata,
      expectedMetadata,
      expectedCells,
      `${writerName}, ${label ?? 'implicit'}`,
    );
    const bytes = await workbook.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const restored = copy.getWorksheet('Report');
      const restoredTable = restored.getTable('Sales');
      assertLabels(
        restored,
        restoredTable.model.columns.map((column) => column.totalsRowLabel ?? null),
        expectedMetadata,
        expectedCells,
        `${writerName} written, ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'} read, ${label ?? 'implicit'}`,
      );
    }
  }
}

console.log(
  `Verified implicit and explicit leading-column totals labels with ${libraries.length} reader/writer libraries`,
);
