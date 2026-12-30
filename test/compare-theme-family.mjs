#!/usr/bin/env node
// Compare Office themeFamily metadata through buffered XLSX edits and saves.
// Usage: node test/compare-theme-family.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const family = {
  name: 'Office & Blue',
  id: '{11111111-2222-3333-4444-555555555555}',
  vid: '{66666666-7777-8888-9999-AAAAAAAAAAAA}',
};
const extUri = '{05A4C25C-085E-4340-85A3-A5531E510DB2}';
const namespace = 'http://schemas.microsoft.com/office/thememl/2012/main';
const familyXml = `<a:extLst><a:ext uri="${extUri}"><thm15:themeFamily xmlns:thm15="${namespace}" name="Office &amp; Blue" id="${family.id}" vid="${family.vid}"/></a:ext></a:extLst>`;

function archiveWithFamily(bytes) {
  const files = unzipSync(new Uint8Array(bytes));
  const theme = strFromU8(files['xl/theme/theme1.xml']);
  assert.match(theme, /<a:theme\b/);
  assert.doesNotMatch(theme, /themeFamily/);
  files['xl/theme/theme1.xml'] = new TextEncoder().encode(
    theme.replace('</a:theme>', `${familyXml}</a:theme>`),
  );
  return zipSync(files);
}

function checkXml(theme, label) {
  assert.equal(typeof theme, 'string', label);
  assert.ok(theme.includes(`<a:ext uri="${extUri}">`), label);
  const record = theme.match(/<thm15:themeFamily\b[^>]*>/)?.[0];
  assert.ok(record, label);
  assert.ok(record.includes(`xmlns:thm15="${namespace}"`), label);
  for (const [key, value] of Object.entries(family)) {
    assert.ok(record.includes(` ${key}="${value.replaceAll('&', '&amp;')}"`), `${label}: ${key}`);
  }
}

function checkArchive(bytes, label) {
  const files = unzipSync(new Uint8Array(bytes));
  checkXml(strFromU8(files['xl/theme/theme1.xml']), label);
}

const seed = new ExcelJS.Workbook();
seed.addWorksheet('Report').getCell('A1').value = 'before';
const input = archiveWithFamily(await seed.xlsx.writeBuffer());
let transfers = 0;
let secondSaves = 0;
let clearChecks = 0;
for (const Writer of libraries) {
  const writerName = Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS';
  const edited = await new Writer.Workbook().xlsx.load(input);
  checkXml(edited.model.themes?.theme1, `${writerName} import`);
  edited.getWorksheet('Report').getCell('A1').value = 'edited';
  const bytes = await edited.xlsx.writeBuffer();
  checkArchive(bytes, `${writerName} writer`);
  for (const Reader of libraries) {
    const readerName = Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS';
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    checkXml(loaded.model.themes?.theme1, `${writerName} to ${readerName}`);
    assert.equal(loaded.getWorksheet('Report').getCell('A1').value, 'edited');
    const second = await loaded.xlsx.writeBuffer();
    checkArchive(second, `${writerName} to ${readerName} second save`);
    const final = await new Writer.Workbook().xlsx.load(second);
    checkXml(final.model.themes?.theme1, `${writerName} to ${readerName} second read`);
    secondSaves++;
    transfers++;
  }
}

for (const Reader of libraries) {
  const readerName = Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS';
  const cleared = await new Reader.Workbook().xlsx.load(input);
  cleared.clearThemes();
  assert.equal(
    cleared.model.themes,
    undefined,
    `${readerName}: clearThemes removes imported theme`,
  );
  const bytes = await cleared.xlsx.writeBuffer();
  const restored = await new Reader.Workbook().xlsx.load(bytes);
  assert.match(
    restored.model.themes.theme1,
    /4F81BD/,
    `${readerName}: clearThemes restores default theme`,
  );
  assert.doesNotMatch(
    restored.model.themes.theme1,
    /themeFamily/,
    `${readerName}: family extension cleared`,
  );
  clearChecks++;
}

console.log(
  `Verified themeFamily with ${transfers} buffered transfers, ${secondSaves} second saves and ${clearChecks} clearThemes checks`,
);
