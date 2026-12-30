#!/usr/bin/env node
// Compare workbook and worksheet defined-name constants.
// Usage: node test/compare-name-constants.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const workbookPath = 'xl/workbook.xml';

async function fixture() {
  const book = new ExcelJS.Workbook();
  const report = book.addWorksheet('Report');
  report.getCell('A1').value = { formula: 'Amount*2' };
  report.getCell('B1').value = { formula: 'Caption' };
  report.getCell('C1').value = { formula: 'Enabled' };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[workbookPath]);
  const names =
    '<definedNames>' +
    '<definedName name="Amount" comment="Tax &amp; fee">-1.25E+2</definedName>' +
    '<definedName name="Enabled">TRUE</definedName>' +
    '<definedName name="Caption" localSheetId="0" hidden="1">&quot;Jan, &quot;&quot;sales&quot;&quot;&quot;</definedName>' +
    '</definedNames>';
  files[workbookPath] = strToU8(xml.replace('</sheets>', `</sheets>${names}`));
  return Buffer.from(zipSync(files));
}

const expected = {
  workbook: [
    { name: 'Amount', value: -125, comment: 'Tax & fee' },
    { name: 'Enabled', value: true },
  ],
  worksheet: [{ name: 'Caption', value: 'Jan, "sales"', hidden: true }],
};

function check(book, hasConstants) {
  const report = book.getWorksheet('Report');
  assert.ok(report);
  for (const [cell, formula] of [
    ['A1', 'Amount*2'],
    ['B1', 'Caption'],
    ['C1', 'Enabled'],
  ]) {
    const value = report.getCell(cell).value;
    assert.equal(typeof value, 'object');
    assert.equal(value.formula, formula);
  }
  assert.deepEqual(book.model.definedNameConstants, hasConstants ? expected.workbook : undefined);
  assert.deepEqual(
    report.model.definedNameConstants,
    hasConstants ? expected.worksheet : undefined,
  );
}

function checkXml(bytes, hasConstants) {
  const xml = strFromU8(unzipSync(bytes)[workbookPath]);
  const names = [...xml.matchAll(/<definedName\b([^>]*)>(.*?)<\/definedName>/g)].map((m) => ({
    attrs: m[1],
    text: m[2].replaceAll('&quot;', '"').replaceAll('&apos;', "'").replaceAll('&amp;', '&'),
  }));
  if (!hasConstants) {
    assert.equal(names.length, 0);
    return;
  }
  assert.equal(names.length, 3);
  const amount = names.find(({ attrs }) => /\bname="Amount"/.test(attrs));
  assert.ok(amount);
  assert.match(amount.text, /^-1(?:25|\.25E\+2)$/);
  assert.equal(Number(amount.text), -125);
  assert.doesNotMatch(amount.attrs, /\blocalSheetId=/);
  assert.match(amount.attrs, /\bcomment="Tax &amp; fee"/);
  const enabled = names.find(({ attrs }) => /\bname="Enabled"/.test(attrs));
  assert.ok(enabled);
  assert.equal(enabled.text, 'TRUE');
  assert.doesNotMatch(enabled.attrs, /\blocalSheetId=/);
  const caption = names.find(({ attrs }) => /\bname="Caption"/.test(attrs));
  assert.ok(caption);
  assert.match(caption.attrs, /\blocalSheetId="0"/);
  assert.match(caption.attrs, /\bhidden="1"/);
  assert.equal(caption.text, '"Jan, ""sales"""');
}

const bytes = await fixture();
checkXml(bytes, true);
let reads = 0;
for (const Reader of libraries) {
  const isExcelTS = Reader === ExcelTS;
  const book = await new Reader.Workbook().xlsx.load(bytes);
  check(book, isExcelTS);
  reads++;
  const saved = await book.xlsx.writeBuffer();
  checkXml(saved, isExcelTS);
  for (const Next of libraries) {
    const second = await new Next.Workbook().xlsx.load(saved);
    check(second, isExcelTS && Next === ExcelTS);
    checkXml(await second.xlsx.writeBuffer(), isExcelTS && Next === ExcelTS);
    reads++;
  }
}
console.log(`Checked defined-name constants in ${reads} document reads and second saves`);
