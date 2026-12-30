#!/usr/bin/env node
// Compare worksheet-scoped names with ExcelJS 4.4.0.
// Usage: node test/compare-local-names.mjs /tmp/excelts-reference [--reference]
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

async function fixture(globalFirst) {
  const book = new ExcelJS.Workbook();
  const first = book.addWorksheet("O'Brien");
  const second = book.addWorksheet('East');
  first.getCell('A1').value = 3;
  second.getCell('A1').value = 4;
  second.getCell('A3').value = 5;
  first.getCell('B1').value = { formula: 'Rate*2' };
  second.getCell('B1').value = { formula: 'Rate*2' };
  const files = unzipSync(await book.xlsx.writeBuffer());
  let xml = strFromU8(files[workbookPath]);
  const globals = '<definedName name="Rate">East!$A$3</definedName>';
  const locals =
    '<definedName name="Rate" localSheetId="0">&apos;O&apos;&apos;Brien&apos;!$A$1</definedName><definedName name="Rate" localSheetId="1">East!$A$1</definedName>';
  const definitions = globalFirst ? globals + locals : locals + globals;
  xml = xml.replace('</sheets>', () => '</sheets><definedNames>' + definitions + '</definedNames>');
  files[workbookPath] = strToU8(xml);
  return Buffer.from(zipSync(files));
}

function check(book, isExcelTS) {
  const first = book.getWorksheet("O'Brien");
  const second = book.getWorksheet('East');
  assert.ok(first && second);
  for (const sheet of [first, second]) {
    const formula = sheet.getCell('B1').value;
    assert.equal(typeof formula, 'object');
    assert.equal(formula.formula, 'Rate*2');
  }
  if (isExcelTS) {
    assert.deepEqual(book.definedNames.model, [{ name: 'Rate', ranges: ['East!$A$3'] }]);
    assert.deepEqual(first.model.localDefinedNames, [
      { name: 'Rate', ranges: ["'O''Brien'!$A$1"] },
    ]);
    assert.deepEqual(second.model.localDefinedNames, [{ name: 'Rate', ranges: ['East!$A$1'] }]);
  }
}

function checkXml(bytes, hasLocals, globalAddress) {
  const xml = strFromU8(unzipSync(bytes)[workbookPath]);
  const names = [...xml.matchAll(/<definedName\b([^>]*)>(.*?)<\/definedName>/g)].map((m) => ({
    attrs: m[1],
    text: m[2].replaceAll('&apos;', "'").replaceAll('&amp;', '&'),
  }));
  if (!hasLocals) {
    assert.equal(names.filter(({ attrs }) => /\blocalSheetId=/.test(attrs)).length, 0);
    assert.equal(names.length, 1);
    assert.equal(names[0].text, globalAddress);
    return;
  }
  assert.equal(names.length, 3);
  const local = names.filter(({ attrs }) => /\blocalSheetId=/.test(attrs));
  assert.equal(local.length, 2);
  assert.ok(
    local.some(
      ({ attrs, text }) => /localSheetId="0"/.test(attrs) && /O''Brien.*\$A\$1/.test(text),
    ),
  );
  assert.ok(
    local.some(({ attrs, text }) => /localSheetId="1"/.test(attrs) && /East!\$A\$1/.test(text)),
  );
  assert.ok(
    names.some(({ attrs, text }) => !/localSheetId=/.test(attrs) && /East!\$A\$3/.test(text)),
  );
}

let reads = 0;
for (const globalFirst of [false, true]) {
  const bytes = await fixture(globalFirst);
  checkXml(bytes, true);
  for (const Reader of libraries) {
    const isReference = Reader === ExcelJS;
    const book = await new Reader.Workbook().xlsx.load(bytes);
    const retained = isReference && globalFirst ? 'East!$A$1' : 'East!$A$3';
    assert.deepEqual(book.definedNames.model, [{ name: 'Rate', ranges: [retained] }]);
    check(book, !isReference);
    reads++;
    const saved = await book.xlsx.writeBuffer();
    checkXml(saved, !isReference, retained);
    for (const Next of libraries) {
      const second = await new Next.Workbook().xlsx.load(saved);
      const hasLocals = !isReference && Next !== ExcelJS;
      check(second, hasLocals);
      assert.deepEqual(second.definedNames.model, [{ name: 'Rate', ranges: [retained] }]);
      checkXml(await second.xlsx.writeBuffer(), hasLocals, retained);
      reads++;
    }
  }
}
console.log(`Checked worksheet-scoped names in ${reads} document reads and second saves`);
