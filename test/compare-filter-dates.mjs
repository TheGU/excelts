#!/usr/bin/env node
// Usage: node test/compare-filter-dates.mjs /tmp/excelts-reference [--reference]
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
  const sheet = book.addWorksheet('Dates');
  sheet.addRows([
    ['Date'],
    [new Date(Date.UTC(2024, 1, 29, 8, 30, 5))],
    ['TBD'],
    [new Date(Date.UTC(2025, 2, 1, 9, 31, 6))],
  ]);
  sheet.getRow(4).hidden = true;
  sheet.autoFilter = 'A1:A4';

  const tableSheet = book.addWorksheet('Table dates');
  tableSheet.addTable({
    name: 'DateTable',
    ref: 'A1',
    headerRow: true,
    columns: [{ name: 'Date', filterButton: true }],
    rows: [
      [new Date(Date.UTC(2024, 1, 29, 8, 30, 5))],
      ['TBD'],
      [new Date(Date.UTC(2025, 2, 1, 9, 31, 6))],
    ],
  });
  tableSheet.getRow(4).hidden = true;

  const files = unzipSync(await book.xlsx.writeBuffer());
  let xml = strFromU8(files[worksheetPath]);
  const source = '<autoFilter ref="A1:A4"/>';
  assert.ok(xml.includes(source), 'ExcelJS must author the worksheet range');
  xml = xml.replace(
    source,
    '<autoFilter ref="A1:A4"><filterColumn colId="0"><filters calendarType="gregorian" blank="1"><filter val="TBD"/><dateGroupItem second="5" year="2024" dateTimeGrouping="second" day="29" minute="30" hour="8" month="2"/></filters></filterColumn></autoFilter>',
  );
  files[worksheetPath] = strToU8(xml);

  xml = strFromU8(files[tablePath]);
  const tableSource = '<filterColumn colId="0" hiddenButton="0"/>';
  assert.ok(xml.includes(tableSource), 'ExcelJS must author the table filter button');
  xml = xml.replace(
    tableSource,
    '<filterColumn colId="0" hiddenButton="0"><filters blank="1" calendarType="gregorian"><filter val="TBD"/><dateGroupItem day="29" month="2" year="2024" dateTimeGrouping="day"/></filters></filterColumn>',
  );
  files[tablePath] = strToU8(xml);
  const bytes = Buffer.from(zipSync(files));
  const output = unzipSync(bytes);
  assert.match(strFromU8(output[worksheetPath]), /dateTimeGrouping="second"/);
  assert.match(strFromU8(output[tablePath]), /dateTimeGrouping="day"/);
  return bytes;
}

function check(book) {
  const sheet = book.getWorksheet('Dates');
  assert.ok(sheet);
  assert.equal(sheet.autoFilter, 'A1:A4');
  assert.equal(sheet.getCell('A2').value.toISOString(), '2024-02-29T08:30:05.000Z');
  assert.equal(sheet.getCell('A3').value, 'TBD');
  assert.equal(sheet.getRow(4).hidden, true);

  const tableSheet = book.getWorksheet('Table dates');
  assert.ok(tableSheet);
  assert.equal(tableSheet.getRow(4).hidden, true);
  assert.equal(tableSheet.getCell('A2').value.toISOString(), '2024-02-29T08:30:05.000Z');
  assert.equal(tableSheet.getCell('A3').value, 'TBD');
  assert.ok(tableSheet.getTable('DateTable'));
}

function checkSavedXml(bytes, retainsCriteria) {
  const files = unzipSync(bytes);
  const worksheet = strFromU8(files[worksheetPath]);
  assert.match(worksheet, /<autoFilter\b[^>]*ref="A1:A4"/);
  assert.equal(/<dateGroupItem\b/.test(worksheet), retainsCriteria);
  if (retainsCriteria) {
    assert.match(
      worksheet,
      /<filters\b[^>]*\bblank="1"[^>]*\bcalendarType="gregorian"|<filters\b[^>]*\bcalendarType="gregorian"[^>]*\bblank="1"/,
    );
    assert.match(worksheet, /<filter\b[^>]*val="TBD"/);
    assert.match(
      worksheet,
      /<dateGroupItem\b(?=[^>]*\byear="2024")(?=[^>]*\bmonth="2")(?=[^>]*\bday="29")(?=[^>]*\bhour="8")(?=[^>]*\bminute="30")(?=[^>]*\bsecond="5")(?=[^>]*\bdateTimeGrouping="second")/,
    );
  }

  const table = strFromU8(files[tablePath]);
  assert.equal(/<dateGroupItem\b/.test(table), retainsCriteria);
  if (retainsCriteria) {
    assert.match(table, /<filter\b[^>]*val="TBD"/);
    assert.match(
      table,
      /<dateGroupItem\b(?=[^>]*\byear="2024")(?=[^>]*\bmonth="2")(?=[^>]*\bday="29")(?=[^>]*\bdateTimeGrouping="day")/,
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
    checkSavedXml(await second.xlsx.writeBuffer(), !isReference && Next !== ExcelJS);
    reads++;
  }
}

console.log(
  `Checked worksheet and table date group filters in ${reads} document reads and second saves`,
);
