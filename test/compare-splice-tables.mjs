#!/usr/bin/env node
// Compare table movement during worksheet row and column splices.
// Usage: node test/compare-splice-tables.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const readers = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const cases = [
  ['insert row 1', 'C4:D7', 'C4:D6', (sheet) => sheet.insertRow(1, ['Title'])],
  ['remove row 1', 'C2:D5', 'C2:D4', (sheet) => sheet.spliceRows(1, 1)],
  ['insert column 1', 'D3:E6', 'D3:E5', (sheet) => sheet.spliceColumns(1, 0, ['Title'])],
  ['remove column 1', 'B3:C6', 'B3:C5', (sheet) => sheet.spliceColumns(1, 1)],
];

function create(Library) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Report');
  sheet.addTable({
    name: 'Sales',
    ref: 'C3',
    headerRow: true,
    totalsRow: true,
    columns: [
      { name: 'Team', totalsRowLabel: 'Total' },
      { name: 'Amount', totalsRowFunction: 'sum' },
    ],
    rows: [
      ['A', 2],
      ['B', 4],
    ],
  });
  return { workbook, sheet };
}

function checkCells(sheet, label, header, data, total) {
  assert.equal(sheet.getCell(header[0]).value, 'Team', `${label}: Team header`);
  assert.equal(sheet.getCell(header[1]).value, 'Amount', `${label}: Amount header`);
  assert.equal(sheet.getCell(data[0][0]).value, 'A', `${label}: first team`);
  assert.equal(sheet.getCell(data[0][1]).value, 2, `${label}: first amount`);
  assert.equal(sheet.getCell(data[1][0]).value, 'B', `${label}: second team`);
  assert.equal(sheet.getCell(data[1][1]).value, 4, `${label}: second amount`);
  assert.equal(sheet.getCell(total[0]).value, 'Total', `${label}: totals label`);
  assert.equal(
    sheet.getCell(total[1]).formula,
    'SUBTOTAL(109,Sales[Amount])',
    `${label}: totals formula`,
  );
}

function checkXml(bytes, tableRef, filterRef, label) {
  const parts = unzipSync(new Uint8Array(bytes));
  const tableXml = strFromU8(parts['xl/tables/table1.xml']);
  const sheetXml = strFromU8(parts['xl/worksheets/sheet1.xml']);
  assert.match(
    tableXml,
    new RegExp(`<table\\b[^>]*\\bref="${tableRef}"`),
    `${label}: table XML ref`,
  );
  assert.match(
    tableXml,
    new RegExp(`<autoFilter\\b[^>]*\\bref="${filterRef}"`),
    `${label}: filter XML ref`,
  );
  assert.match(sheetXml, /<tablePart\b/, `${label}: worksheet table part`);
}

const layouts = [
  [
    ['C4', 'D4'],
    [
      ['C5', 'D5'],
      ['C6', 'D6'],
    ],
    ['C7', 'D7'],
  ],
  [
    ['C2', 'D2'],
    [
      ['C3', 'D3'],
      ['C4', 'D4'],
    ],
    ['C5', 'D5'],
  ],
  [
    ['D3', 'E3'],
    [
      ['D4', 'E4'],
      ['D5', 'E5'],
    ],
    ['D6', 'E6'],
  ],
  [
    ['B3', 'C3'],
    [
      ['B4', 'C4'],
      ['B5', 'C5'],
    ],
    ['B6', 'C6'],
  ],
];
let transfers = 0;
for (const [index, [name, expectedRef, expectedFilter, edit]] of cases.entries()) {
  const [header, data, total] = layouts[index];
  for (const [writerName, Writer] of [
    ['ExcelJS', ExcelJS],
    ...(ExcelTS ? [['ExcelTS', ExcelTS]] : []),
  ]) {
    const { workbook, sheet } = create(Writer);
    edit(sheet);
    checkCells(sheet, `${name}: ${writerName} worksheet`, header, data, total);
    const bytes = await workbook.xlsx.writeBuffer();
    const actualRef = writerName === 'ExcelJS' ? 'C3:D6' : expectedRef;
    const actualFilter = writerName === 'ExcelJS' ? 'C3:D5' : expectedFilter;
    checkXml(bytes, actualRef, actualFilter, `${name}: ${writerName}`);
    for (const Reader of readers) {
      const restored = await new Reader.Workbook().xlsx.load(bytes);
      checkCells(
        restored.getWorksheet('Report'),
        `${name}: ${writerName} to ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`,
        header,
        data,
        total,
      );
      if (Writer === ExcelTS) {
        const table = restored.getWorksheet('Report').getTable('Sales');
        assert.equal(table.ref, Reader === ExcelJS ? undefined : expectedRef.split(':')[0]);
        assert.equal(table.table.tableRef, expectedRef);
        assert.equal(table.table.autoFilterRef, expectedFilter);
        const saved = await restored.xlsx.writeBuffer();
        checkXml(saved, expectedRef, expectedFilter, name + ' second save');
        const copy = await new ExcelTS.Workbook().xlsx.load(saved);
        checkCells(copy.getWorksheet('Report'), name + ' second read', header, data, total);
      }
      transfers++;
    }
  }
}
console.log(`Verified four table splice cases across ${transfers} XLSX writer/reader transfers`);
