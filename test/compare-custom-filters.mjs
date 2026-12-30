#!/usr/bin/env node
// Usage: node test/compare-custom-filters.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const worksheetPath = 'xl/worksheets/sheet1.xml';
const tablePath = 'xl/tables/table1.xml';

async function fixture() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Numbers');
  sheet.addRows([
    ['Item', 'Amount'],
    ['one', 1],
    ['two', 2],
    ['three', 3],
  ]);
  sheet.getRow(3).hidden = true;
  sheet.autoFilter = 'A1:B4';

  const staff = book.addWorksheet('Staff');
  staff.addTable({
    name: 'Staff',
    ref: 'B2',
    headerRow: true,
    columns: [
      { name: 'Team', filterButton: true },
      { name: 'Name', filterButton: false },
    ],
    rows: [
      ['Sales', 'A'],
      ['HR', 'B'],
      ['R&D', 'C'],
    ],
  });
  staff.getRow(4).hidden = true;

  const files = unzipSync(await book.xlsx.writeBuffer());
  let xml = strFromU8(files[worksheetPath]);
  const source = '<autoFilter ref="A1:B4"/>';
  assert.ok(xml.includes(source), 'ExcelJS must author the worksheet range');
  xml = xml.replace(
    source,
    '<autoFilter ref="A1:B4"><filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="1"/><customFilter operator="lessThan" val="3"/></customFilters></filterColumn></autoFilter>',
  );
  files[worksheetPath] = strToU8(xml);

  xml = strFromU8(files[tablePath]);
  const tableSource = '<filterColumn colId="0" hiddenButton="0"/>';
  assert.ok(xml.includes(tableSource), 'ExcelJS must author the Team filter button');
  xml = xml.replace(
    tableSource,
    '<filterColumn colId="0" hiddenButton="0"><customFilters><customFilter val="S*"/><customFilter operator="equal" val="R*"/></customFilters></filterColumn>',
  );
  files[tablePath] = strToU8(xml);
  const bytes = Buffer.from(zipSync(files));
  const output = unzipSync(bytes);
  assert.match(strFromU8(output[worksheetPath]), /<customFilters and="1">/);
  assert.match(
    strFromU8(output[tablePath]),
    /<customFilter val="S\*"\/><customFilter operator="equal" val="R\*"\/>/,
  );
  return bytes;
}

function check(book) {
  const numbers = book.getWorksheet('Numbers');
  assert.ok(numbers);
  assert.equal(numbers.autoFilter, 'A1:B4');
  assert.equal(numbers.getRow(3).hidden, true);
  assert.equal(numbers.getCell('B3').value, 2);

  const staff = book.getWorksheet('Staff');
  assert.ok(staff);
  const table = staff.getTable('Staff');
  assert.ok(table);
  assert.equal(table.getColumn(0).filterButton, true);
  assert.equal(table.getColumn(1).filterButton, false);
  assert.equal(staff.getRow(4).hidden, true);
  assert.equal(staff.getCell('B3').value, 'Sales');
  assert.equal(staff.getCell('C5').value, 'C');
}

function checkSavedXml(bytes, retainsCriteria) {
  const files = unzipSync(bytes);
  const worksheet = strFromU8(files[worksheetPath]);
  assert.match(worksheet, /<autoFilter ref="A1:B4"/);
  assert.equal(/<customFilters\b/.test(worksheet), retainsCriteria);
  if (retainsCriteria) {
    assert.match(worksheet, /<customFilters and="1">/);
    assert.match(worksheet, /operator="greaterThanOrEqual" val="1"/);
    assert.match(worksheet, /operator="lessThan" val="3"/);
  }

  const table = strFromU8(files[tablePath]);
  assert.match(table, /<filterColumn colId="0" hiddenButton="0"/);
  assert.match(table, /<filterColumn colId="1" hiddenButton="1"/);
  assert.equal(/<customFilters\b/.test(table), retainsCriteria);
  if (retainsCriteria) {
    assert.match(table, /<customFilter val="S\*"\/>/);
    assert.match(table, /<customFilter operator="equal" val="R\*"\/>/);
  }
}

const bytes = await fixture();
let reads = 0;
for (const Reader of libraries) {
  const isReference = Reader === ExcelJS;
  const book = await new Reader.Workbook().xlsx.load(bytes);
  check(book);
  reads++;
  const saved = await book.xlsx.writeBuffer();
  checkSavedXml(saved, !isReference);
  for (const Next of libraries) {
    const second = await new Next.Workbook().xlsx.load(saved);
    check(second);
    reads++;
  }
}

console.log(
  `Checked worksheet and table custom filters in ${reads} document reads and second saves`,
);
