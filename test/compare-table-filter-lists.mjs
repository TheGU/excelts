#!/usr/bin/env node
// Usage: node test/compare-table-filter-lists.mjs /tmp/excelts-reference [--reference]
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

const path = 'xl/tables/table1.xml';

async function fixture() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Staff');
  sheet.addTable({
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
  sheet.getRow(4).hidden = true;
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[path]);
  const source = '<filterColumn colId="0" hiddenButton="0"/>';
  assert.ok(xml.includes(source), 'ExcelJS must author the first filter button');
  const patched = xml.replace(
    source,
    '<filterColumn colId="0" hiddenButton="0"><filters blank="1"><filter val="Sales"/><filter val="R&amp;D"/></filters></filterColumn>',
  );
  assert.notEqual(patched, xml, 'table filter XML must be patched');
  files[path] = strToU8(patched);
  const bytes = Buffer.from(zipSync(files));
  const output = strFromU8(unzipSync(bytes)[path]);
  assert.match(
    output,
    /<filters blank="1"><filter val="Sales"\/><filter val="R&amp;D"\/><\/filters>/,
  );
  return bytes;
}

function check(book) {
  const sheet = book.getWorksheet('Staff');
  assert.ok(sheet);
  const table = sheet.getTable('Staff');
  assert.ok(table);
  assert.equal(table.getColumn(0).filterButton, true);
  assert.equal(table.getColumn(1).filterButton, false);
  assert.equal(sheet.getCell('B3').value, 'Sales');
  assert.equal(sheet.getCell('C3').value, 'A');
  assert.equal(sheet.getCell('B4').value, 'HR');
  assert.equal(sheet.getCell('C4').value, 'B');
  assert.equal(sheet.getCell('B5').value, 'R&D');
  assert.equal(sheet.getCell('C5').value, 'C');
  assert.equal(sheet.getRow(4).hidden, true);
}

function checkSavedXml(bytes, retainsCriteria) {
  const xml = strFromU8(unzipSync(bytes)[path]);
  assert.match(xml, /<filterColumn colId="0" hiddenButton="0"/);
  assert.match(xml, /<filterColumn colId="1" hiddenButton="1"/);
  assert.equal(/<filters\b/.test(xml), retainsCriteria);
  if (retainsCriteria) {
    assert.match(
      xml,
      /<filters blank="1"><filter val="Sales"\/><filter val="R&amp;D"\/><\/filters>/,
    );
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

console.log(`Checked table value lists in ${reads} document reads and second saves`);
