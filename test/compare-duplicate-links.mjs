#!/usr/bin/env node
// Compare direct merge links copied by duplicateRow.
// Usage: node test/compare-duplicate-links.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const readers = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function create(Library, masterRow, ignoreStyle, insert) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Report');
  const master = sheet.getCell(`C${masterRow}`);
  master.value = 'title';
  master.font = { italic: true };
  const linked = sheet.getCell('E3');
  linked.font = { bold: true };
  linked.merge(master, ignoreStyle);
  sheet.getCell('A4').value = 'marker';
  sheet.duplicateRow(3, 2, insert);
  return { workbook, sheet };
}

function check(sheet, scenario, label, reloaded = false) {
  const { masterRow, ignoreStyle, insert, upstream } = scenario;
  const source = sheet.getCell('E3');
  const master = sheet.getCell(`C${masterRow}`);
  const linked = !reloaded || upstream;
  assert.equal(sheet.getCell('A4').value, null, label);
  assert.equal(sheet.getCell('A6').value, insert ? 'marker' : null, label);
  assert.equal(master.value, 'title', label);
  assert.equal(source.master, linked ? master : source, label);
  assert.equal(source.value, linked ? 'title' : null, label);
  assert.equal(Boolean(source.font.bold), ignoreStyle, label);
  assert.equal(Boolean(source.font.italic), !ignoreStyle, label);
  for (const row of [4, 5]) {
    const copy = sheet.getCell(`E${row}`);
    assert.equal(copy.isMerged, false, `${label}: ${copy.address} independent merge state`);
    assert.equal(copy.value, 'title', `${label}: ${copy.address} independent value`);
    assert.equal(sheet.getCell(`C${row}`).value, masterRow === 3 ? 'title' : null, label);
    if (!reloaded) assert.equal(copy.style, source.style, label);
    else assert.deepEqual(copy.style, source.style, label);
  }
}

function checkXml(bytes, { masterRow, upstream }, label) {
  const files = unzipSync(new Uint8Array(bytes));
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  // ExcelJS turns the sparse source link into a rectangle enclosing unlinked cells.
  const ranges = [...xml.matchAll(/<mergeCell ref="([^"]+)"/g)].map(([, ref]) => ref);
  assert.deepEqual(ranges, upstream ? [`C${masterRow}:E3`] : [], label);
  for (const row of [4, 5]) {
    assert.match(xml, new RegExp(`<c r="E${row}"[^>]* t="s"><v>[0-9]+</v></c>`), label);
  }
}

let transfers = 0;
for (const ignoreStyle of [false, true]) {
  for (const insert of [true, false]) {
    for (const masterRow of [2, 3]) {
      for (const Writer of readers) {
        const { workbook, sheet } = create(Writer, masterRow, ignoreStyle, insert);
        const upstream = Writer === ExcelJS;
        const scenario = { masterRow, ignoreStyle, insert, upstream };
        const label = `C${masterRow} ${ignoreStyle ? 'ignoreStyle' : 'style'} ${insert ? 'insert' : 'overwrite'} ${upstream ? 'ExcelJS' : 'ExcelTS'}`;
        check(sheet, scenario, `${label} before save`);
        const bytes = await workbook.xlsx.writeBuffer();
        checkXml(bytes, scenario, label);
        for (const Reader of readers) {
          const restored = await new Reader.Workbook().xlsx.load(bytes);
          const transfer = `${label} to ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`;
          check(restored.getWorksheet('Report'), scenario, transfer, true);
          const saved = await restored.xlsx.writeBuffer();
          checkXml(saved, scenario, `${transfer} second save`);
          const SecondReader = ExcelTS ?? ExcelJS;
          const second = await new SecondReader.Workbook().xlsx.load(saved);
          check(second.getWorksheet('Report'), scenario, `${transfer} second save`, true);
          transfers++;
        }
      }
    }
  }
}
console.log(
  referenceOnly
    ? 'Verified ExcelJS duplicateRow direct links'
    : `Verified duplicateRow direct links across ${transfers} XLSX transfers and second saves`,
);
