#!/usr/bin/env node
// Usage: node test/compare-worksheet-chunks.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const fragment =
  '<row r="2"><c r="B2" t="inlineStr"><is><t>李 &amp; Ada</t></is></c></row><row r="3"><c r="A3"><v>17</v></c></row>';
const bytes = Buffer.from(fragment);
const split = (needle, within) => {
  const at = bytes.indexOf(Buffer.from(needle));
  assert.notEqual(at, -1);
  return at + within;
};
// Deliberately divide a UTF-8 code point, an XML entity, and tag names.
const cuts = [
  split('李', 1),
  split('&amp;', 3),
  split('<c r=', 2),
  split('</is>', 3),
  split('<row r="3', 4),
].sort((a, b) => a - b);
const chunks = [0, ...cuts, bytes.length]
  .slice(1)
  .map((end, i, bounds) => bytes.subarray(i ? bounds[i - 1] : 0, end));

for (const Source of libraries) {
  const writer = new Source.stream.xlsx.WorkbookWriter({ useSharedStrings: true });
  const sheet = writer.addWorksheet('Rows');
  const events = [];
  sheet.stream.on('finish', () => events.push('finish'));
  sheet.stream.once('zipped', () => events.push('zipped'));
  sheet.addRow(['Start']).commit();
  const results = [];
  for (const chunk of chunks) results.push(await sheet.stream.write(chunk));
  assert.deepEqual(
    results,
    chunks.map(() => true),
  );
  sheet.commit();
  assert.deepEqual(events, ['zipped', 'finish']);
  await writer.commit();
  const archive = writer.stream.read();
  assert.ok(archive);
  const files = unzipSync(archive);
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<row r="1"/);
  assert.match(xml, /<row r="2"/);
  assert.match(xml, /<row r="3"/);
  assert.match(xml + strFromU8(files['xl/sharedStrings.xml']), /李 &amp; Ada/);
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(archive);
    const loadedSheet = loaded.getWorksheet('Rows');
    assert.equal(loadedSheet.getCell('A1').value, 'Start');
    assert.equal(loadedSheet.getCell('B2').value, '李 & Ada');
    assert.equal(loadedSheet.getCell('A3').value, 17);
  }
}

console.log(`Checked split worksheet XML chunks across ${libraries.length} writer(s)`);
