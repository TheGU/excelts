#!/usr/bin/env node
// Compare worksheet splices that remove a complete table.
// Usage: node test/compare-splice-removed-tables.mjs /tmp/excelts-reference [--reference]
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
const readers = [['ExcelJS', ExcelJS], ...(ExcelTS ? [['ExcelTS', ExcelTS]] : [])];
const cases = [
  { name: 'delete rows', marker: 'E3', edit: (s) => s.spliceRows(3, 4) },
  { name: 'delete columns', marker: 'C7', edit: (s) => s.spliceColumns(3, 2) },
  {
    name: 'equal row replacement',
    marker: 'E7',
    edit: (s) => s.spliceRows(3, 4, ['x'], ['y'], [], []),
  },
  { name: 'shrink rows', marker: 'E5', edit: (s) => s.spliceRows(3, 4, ['x'], ['y']) },
  { name: 'replace columns', marker: 'E7', edit: (s) => s.spliceColumns(3, 2, ['x'], ['y']) },
];

function create(Library, c) {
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
  sheet.getCell('E7').value = 55;
  c.edit(sheet);
  return { workbook, sheet };
}

function checkSheet(sheet, c, writerName, label) {
  assert.equal(sheet.getCell(c.marker).value, 55, `${label}: marker`);
  const table = sheet.getTable('Sales');
  if (writerName === 'ExcelJS') {
    assert.ok(table, `${label}: upstream keeps stale table handle`);
    assert.equal(table.table.tableRef, 'C3:D6', `${label}: upstream table metadata`);
  } else {
    assert.equal(table, undefined, `${label}: removed table handle`);
    assert.equal(sheet.getCell('C3').value ?? null, null, `${label}: table header cleared`);
  }
}

function checkXml(bytes, writerName, c, label) {
  const parts = unzipSync(new Uint8Array(bytes));
  const sheet = strFromU8(parts['xl/worksheets/sheet1.xml']);
  const rels = parts['xl/worksheets/_rels/sheet1.xml.rels'];
  if (writerName === 'ExcelJS') {
    assert.ok(parts['xl/tables/table1.xml'], `${label}: stale upstream table part`);
    assert.match(sheet, /<tablePart\b/, `${label}: stale upstream worksheet table part`);
    assert.ok(rels, `${label}: stale upstream relationship part`);
    assert.match(strFromU8(rels), /relationships\/table/, `${label}: stale table relationship`);
    assert.match(
      strFromU8(parts['xl/tables/table1.xml']),
      /ref="C3:D6"/,
      `${label}: stale table bounds`,
    );
    if (c.name === 'delete rows') {
      for (const ref of ['C4', 'D4', 'C5', 'D5', 'C6', 'D6']) {
        assert.match(
          sheet,
          new RegExp(`<c\\b[^>]*\\br="${ref}"`),
          `${label}: retained upstream stale cell ${ref}`,
        );
      }
    }
  } else {
    assert.ok(
      !Object.keys(parts).some((path) => /^xl\/tables\/[^/]+\.xml$/.test(path)),
      `${label}: no table part`,
    );
    assert.doesNotMatch(
      strFromU8(parts['[Content_Types].xml']),
      /\/xl\/tables\//,
      `${label}: no table content type`,
    );
    assert.doesNotMatch(sheet, /<tablePart\b/, `${label}: no worksheet table part`);
    assert.ok(
      !rels || !/relationships\/table/.test(strFromU8(rels)),
      `${label}: no table relationship`,
    );
    assert.doesNotMatch(
      sheet,
      /<c\b[^>]*\br="[CD][3-6]"/,
      `${label}: no cells in removed table bounds`,
    );
  }
}

let transfers = 0;
for (const c of cases) {
  for (const [writerName, Writer] of readers) {
    const { workbook, sheet } = create(Writer, c);
    const label = `${c.name}: ${writerName}`;
    checkSheet(sheet, c, writerName, label);
    const bytes = await workbook.xlsx.writeBuffer();
    checkXml(bytes, writerName, c, label);
    for (const [readerName, Reader] of readers) {
      const pair = `${label} to ${readerName}`;
      const restored = await new Reader.Workbook().xlsx.load(bytes);
      checkSheet(restored.getWorksheet('Report'), c, writerName, pair);
      const second = await restored.xlsx.writeBuffer();
      checkXml(second, writerName, c, `${pair} second save`);
      const again = await new Reader.Workbook().xlsx.load(second);
      checkSheet(again.getWorksheet('Report'), c, writerName, `${pair} second read`);
      transfers++;
    }
  }
}
assert.equal(transfers, referenceOnly ? 5 : 20);
console.log(
  `Verified ${cases.length} complete table removal splices across ${transfers} XLSX transfers and second saves`,
);
