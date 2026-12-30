#!/usr/bin/env node
// Compare a worksheet-scoped name that points to another worksheet.
// Usage: node test/compare-name-targets.mjs /tmp/excelts-reference [--reference]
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
  const inputs = book.addWorksheet('Inputs');
  inputs.getCell('A1').value = 5;
  report.getCell('B1').value = { formula: 'Rate*2' };
  const files = unzipSync(await book.xlsx.writeBuffer());
  let xml = strFromU8(files[workbookPath]);
  xml = xml.replace(
    '</sheets>',
    '</sheets><definedNames><definedName name="Rate" localSheetId="0">Inputs!$A$1</definedName></definedNames>',
  );
  files[workbookPath] = strToU8(xml);
  return Buffer.from(zipSync(files));
}

function check(book, hasLocal) {
  const report = book.getWorksheet('Report');
  const inputs = book.getWorksheet('Inputs');
  assert.ok(report && inputs);
  assert.equal(inputs.getCell('A1').value, 5);
  const formula = report.getCell('B1').value;
  assert.equal(typeof formula, 'object');
  assert.equal(formula.formula, 'Rate*2');
  const records = [{ name: 'Rate', ranges: ['Inputs!$A$1'] }];
  assert.deepEqual(book.definedNames.model, hasLocal ? [] : records);
  assert.deepEqual(report.model.localDefinedNames, hasLocal ? records : undefined);
  assert.equal(inputs.model.localDefinedNames, undefined);
}

function checkXml(bytes, hasLocal) {
  const xml = strFromU8(unzipSync(bytes)[workbookPath]);
  const names = [...xml.matchAll(/<definedName\b([^>]*)>(.*?)<\/definedName>/g)].map((m) => ({
    attrs: m[1],
    text: m[2].replaceAll('&apos;', "'").replaceAll('&amp;', '&'),
  }));
  assert.equal(names.length, 1);
  assert.match(names[0].attrs, /\bname="Rate"/);
  assert.equal(/\blocalSheetId="(.*?)"/.exec(names[0].attrs)?.[1], hasLocal ? '0' : undefined);
  assert.equal(names[0].text, 'Inputs!$A$1');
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
console.log(`Checked cross-worksheet local names in ${reads} document reads and second saves`);
