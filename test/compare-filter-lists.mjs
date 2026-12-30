#!/usr/bin/env node
// Usage: node test/compare-filter-lists.mjs /tmp/excelts-reference [--reference]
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

const path = 'xl/worksheets/sheet1.xml';

async function fixture() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Sales & Returns');
  sheet.addRows([
    ['Dept', 'USD'],
    ['Sales', 2],
    ['HR', 3],
    [null, 1],
    ['R&D', 4],
  ]);
  sheet.getRow(3).hidden = true;
  sheet.autoFilter = 'A1:B5';
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[path]);
  assert.match(xml, /<autoFilter ref="A1:B5"\s*\/>/);
  const patched = xml.replace(
    '<autoFilter ref="A1:B5"/>',
    '<autoFilter ref="A1:B5"><filterColumn colId="0" hiddenButton="0" showButton="1"><filters blank="1"><filter val="Sales"/><filter val="R&amp;D"/></filters></filterColumn></autoFilter>',
  );
  assert.notEqual(patched, xml, 'worksheet autoFilter XML must be patched');
  files[path] = strToU8(patched);
  const bytes = Buffer.from(zipSync(files));
  const output = strFromU8(unzipSync(bytes)[path]);
  assert.match(output, /<filterColumn colId="0" hiddenButton="0" showButton="1">/);
  assert.match(
    output,
    /<filters blank="1"><filter val="Sales"\/><filter val="R&amp;D"\/><\/filters>/,
  );
  return bytes;
}

function check(book, { ignored = false } = {}) {
  const sheet = book.getWorksheet('Sales & Returns');
  assert.ok(sheet);
  assert.equal(sheet.getRow(3).hidden, true);
  assert.equal(sheet.getCell('A5').value, 'R&D');
  if (ignored) {
    assert.equal(sheet.autoFilter, undefined);
  } else {
    assert.equal(sheet.autoFilter, 'A1:B5');
  }
}

function checkSavedXml(bytes, retainsCriteria) {
  const xml = strFromU8(unzipSync(bytes)[path]);
  assert.match(xml, /<autoFilter ref="A1:B5"/);
  assert.equal(/<filterColumn\b/.test(xml), retainsCriteria);
  if (retainsCriteria) {
    assert.match(xml, /colId="0" hiddenButton="0" showButton="1"/);
    assert.match(xml, /blank="1"/);
    assert.match(xml, /val="Sales"/);
    assert.match(xml, /val="R&amp;D"/);
  }
}

const bytes = await fixture();
let reads = 0;
for (const Reader of libraries) {
  const isReference = Reader === ExcelJS;
  const book = await new Reader.Workbook().xlsx.load(bytes);
  check(book);
  reads++;
  const ignored = await new Reader.Workbook().xlsx.load(bytes, { ignoreNodes: ['autoFilter'] });
  check(ignored, { ignored: true });
  reads++;

  const saved = await book.xlsx.writeBuffer();
  checkSavedXml(saved, !isReference);
  for (const Next of libraries) {
    const second = await new Next.Workbook().xlsx.load(saved);
    check(second);
    reads++;
  }
}

console.log(`Checked autoFilter value lists in ${reads} document reads and second saves`);
