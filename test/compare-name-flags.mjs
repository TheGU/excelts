#!/usr/bin/env node
// Compare workbook-level range-name visibility and comments.
// Usage: node test/compare-name-flags.mjs /tmp/excelts-reference [--reference]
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
  const inputs = book.addWorksheet('Inputs');
  inputs.getCell('A1').value = 5;
  inputs.getCell('B1').value = { formula: 'Rate*2' };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[workbookPath]);
  const names =
    '<definedNames><definedName name="Rate" hidden="1" comment="Tax &amp; fee">\'Inputs\'!$A$1</definedName></definedNames>';
  files[workbookPath] = strToU8(xml.replace('</sheets>', `</sheets>${names}`));
  return Buffer.from(zipSync(files));
}

function check(book, hasFlags, target = 'Inputs!$A$2') {
  const inputs = book.getWorksheet('Inputs');
  assert.ok(inputs);
  assert.equal(inputs.getCell('A1').value, null);
  assert.equal(inputs.getCell('A2').value, 5);
  const formula = inputs.getCell('B2').value;
  assert.equal(typeof formula, 'object');
  assert.equal(formula.formula, 'Rate*2');
  const records = [
    { name: 'Rate', ranges: [target], ...(hasFlags ? { hidden: true, comment: 'Tax & fee' } : {}) },
  ];
  assert.deepEqual(book.definedNames.model, records);
}

function checkXml(bytes, hasFlags, target = 'Inputs!$A$2') {
  const xml = strFromU8(unzipSync(bytes)[workbookPath]);
  const names = [...xml.matchAll(/<definedName\b([^>]*)>(.*?)<\/definedName>/g)].map((m) => ({
    attrs: m[1],
    text: m[2].replaceAll('&apos;', "'").replaceAll('&amp;', '&'),
  }));
  assert.equal(names.length, 1);
  assert.match(names[0].attrs, /\bname="Rate"/);
  assert.doesNotMatch(names[0].attrs, /\blocalSheetId=/);
  assert.equal(names[0].text.replaceAll("'", ''), target.replaceAll("'", ''));
  if (hasFlags) {
    assert.match(names[0].attrs, /\bhidden="1"/);
    assert.match(names[0].attrs, /\bcomment="Tax &amp; fee"/);
  } else {
    assert.doesNotMatch(names[0].attrs, /\bhidden=/);
    assert.doesNotMatch(names[0].attrs, /\bcomment=/);
  }
}

const bytes = await fixture();
checkXml(bytes, true, "'Inputs'!$A$1");
let reads = 0;
for (const Reader of libraries) {
  const isExcelTS = Reader === ExcelTS;
  const book = await new Reader.Workbook().xlsx.load(bytes);
  assert.deepEqual(book.definedNames.model, [
    {
      name: 'Rate',
      ranges: ['Inputs!$A$1'],
      ...(isExcelTS ? { hidden: true, comment: 'Tax & fee' } : {}),
    },
  ]);
  book.getWorksheet('Inputs').spliceRows(1, 0, []);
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
console.log(
  `Checked workbook range-name flags after row insertion in ${reads} document reads and second saves`,
);
