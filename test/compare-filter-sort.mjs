#!/usr/bin/env node
// Usage: node test/compare-filter-sort.mjs /tmp/excelts-reference [--reference]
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

async function fixture() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Sorted');
  sheet.addRows([
    ['Name', 'Count'],
    ['Pen', 3],
    ['Ink', 3],
    ['Pad', 1],
  ]);
  sheet.getRow(3).hidden = true;
  sheet.autoFilter = 'A1:B4';

  const files = unzipSync(await book.xlsx.writeBuffer());
  let xml = strFromU8(files[worksheetPath]);
  const source = '<autoFilter ref="A1:B4"/>';
  assert.ok(xml.includes(source), 'ExcelJS must author the worksheet range');
  xml = xml.replace(
    source,
    '<autoFilter ref="A1:B4"><filterColumn colId="0"><filters><filter val="Pen"/><filter val="Pad"/></filters></filterColumn><sortState ref="A1:B4" caseSensitive="1"><sortCondition ref="B2:B4" descending="1"/><sortCondition ref="A2:A4" customList="Pen,Ink,Pad" descending="0"/></sortState></autoFilter>',
  );
  files[worksheetPath] = strToU8(xml);
  const bytes = Buffer.from(zipSync(files));
  assert.match(strFromU8(unzipSync(bytes)[worksheetPath]), /sortState ref="A1:B4"/);
  return bytes;
}

function check(book) {
  const sheet = book.getWorksheet('Sorted');
  assert.ok(sheet);
  assert.equal(sheet.autoFilter, 'A1:B4');
  assert.deepEqual(
    [
      sheet.getCell('A2').value,
      sheet.getCell('B2').value,
      sheet.getCell('A3').value,
      sheet.getCell('B3').value,
      sheet.getCell('A4').value,
      sheet.getCell('B4').value,
    ],
    ['Pen', 3, 'Ink', 3, 'Pad', 1],
  );
  assert.equal(sheet.getRow(3).hidden, true);
}

function checkSavedXml(bytes, retainsFilter, retainsSort) {
  const worksheet = strFromU8(unzipSync(bytes)[worksheetPath]);
  assert.match(worksheet, /<autoFilter\b[^>]*ref="A1:B4"/);
  assert.equal(/<filterColumn\b/.test(worksheet), retainsFilter);
  if (retainsFilter) {
    assert.match(worksheet, /<filter\b[^>]*val="Pen"/);
    assert.match(worksheet, /<filter\b[^>]*val="Pad"/);
  }
  assert.equal(/<sortState\b/.test(worksheet), retainsSort);
  if (retainsSort) {
    assert.deepEqual(
      Array.from(worksheet.matchAll(/<sortCondition\b[^>]*\bref="([^"]+)"/g), (m) => m[1]),
      ['B2:B4', 'A2:A4'],
    );
    assert.match(worksheet, /<sortState\b(?=[^>]*\bref="A1:B4")(?=[^>]*\bcaseSensitive="1")/);
    assert.match(worksheet, /<sortCondition\b(?=[^>]*\bref="B2:B4")(?=[^>]*\bdescending="1")/);
    assert.match(
      worksheet,
      /<sortCondition\b(?=[^>]*\bref="A2:A4")(?=[^>]*\bcustomList="Pen,Ink,Pad")(?=[^>]*\bdescending="0")/,
    );
  }
}

const bytes = await fixture();
let reads = 0;
for (const Reader of libraries) {
  const isReference = Reader === ExcelJS;
  const book = await new Reader.Workbook().xlsx.load(bytes);
  check(book);
  const saved = await book.xlsx.writeBuffer();
  checkSavedXml(saved, !isReference, !isReference);
  for (const Next of libraries) {
    const second = await new Next.Workbook().xlsx.load(saved);
    check(second);
    checkSavedXml(
      await second.xlsx.writeBuffer(),
      !isReference && Next !== ExcelJS,
      !isReference && Next !== ExcelJS,
    );
    reads++;
  }
}

console.log(
  `Checked worksheet value sort filters in ${reads + libraries.length} document reads and second saves`,
);
