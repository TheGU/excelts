#!/usr/bin/env node
// Usage: node test/compare-worksheet-indexes.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const styleModel = { numFmt: '0.00', font: { bold: true } };
const fragment = '<row r="2"><c r="A2" t="s"><v>0</v></c><c r="B2" s="1"><v>4.5</v></c></row>';
const bytes = Buffer.from(fragment);
const splitAt = (needle, offset) => {
  const index = bytes.indexOf(Buffer.from(needle));
  assert.notEqual(index, -1);
  return index + offset;
};
const cuts = [splitAt('<v>0', 2), splitAt('<c r="B2"', 5), splitAt('</row>', 3)].sort(
  (a, b) => a - b,
);
const chunks = [0, ...cuts, bytes.length]
  .slice(1)
  .map((end, index, bounds) => bytes.subarray(index ? bounds[index - 1] : 0, end));

async function verify(Writer, Readers, useSharedStrings) {
  const writer = new Writer.stream.xlsx.WorkbookWriter({
    useSharedStrings,
    useStyles: true,
  });
  const sheet = writer.addWorksheet('Indexes');
  sheet.addRow([1]).commit();
  const stringId = writer.sharedStrings.add('Registered');
  const styleId = writer.styles.addStyleModel(styleModel);
  assert.equal(stringId, 0);
  assert.equal(styleId, 1);
  assert.equal(writer.sharedStrings.totalRefs, 1);

  for (const chunk of chunks) assert.equal(await sheet.stream.write(chunk), true);
  assert.equal(writer.sharedStrings.totalRefs, 1);
  sheet.commit();
  await writer.commit();
  const archive = writer.stream.read();
  assert.ok(archive);
  const files = unzipSync(archive);
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<row r="1"/);
  assert.match(xml, /<row r="2"/);
  assert.match(xml, /<c r="A2" t="s"><v>0<\/v><\/c>/);
  assert.match(xml, /<c r="B2" s="1"><v>4\.5<\/v><\/c>/);
  assert.match(strFromU8(files['xl/sharedStrings.xml']), /Registered/);
  assert.match(strFromU8(files['xl/styles.xml']), /numFmtId="2"/);

  for (const Reader of Readers) {
    const loaded = await new Reader.Workbook().xlsx.load(archive);
    const loadedSheet = loaded.getWorksheet('Indexes');
    assert.equal(loadedSheet.getCell('A1').value, 1);
    assert.equal(loadedSheet.getCell('A2').value, 'Registered');
    const cell = loadedSheet.getCell('B2');
    assert.equal(cell.value, 4.5);
    assert.equal(cell.font.bold, true);
    assert.equal(cell.numFmt, '0.00');
  }
}

for (const Writer of libraries) {
  await verify(Writer, libraries, false);
  await verify(Writer, libraries, true);
}

console.log(`Checked registered worksheet indexes across ${libraries.length} writer(s)`);
