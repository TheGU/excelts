#!/usr/bin/env node
// Usage: node test/compare-worksheet-controls.mjs /tmp/excelts-reference [--reference]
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

async function check(Source, automatic) {
  const writer = new Source.stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Rows');
  const stream = sheet.stream;
  assert.equal(stream.paused, true);
  assert.equal(stream.corked, false);
  assert.equal(stream.encoding, null);
  stream.setEncoding('hex');
  assert.equal(stream.encoding, 'hex');
  stream.cork();
  stream.cork();
  assert.equal(stream.corked, true);
  stream.uncork();
  assert.equal(stream.corked, false);
  stream.cork();
  assert.equal(stream.corked, true);

  const events = [];
  stream.once('zipped', () => events.push('zipped'));
  stream.once('finish', () => events.push('finish'));
  sheet.addRow(['ordinary']).commit();
  assert.equal(await stream.write('<row r="2"><c r="A2"><v>42</v></c>'), true);
  assert.equal(await stream.write('</row>'), true);
  if (automatic) {
    await writer.commit();
  } else {
    sheet.commit();
    assert.equal(stream.corked, true);
    assert.deepEqual(events, ['zipped', 'finish']);
    await writer.commit();
  }
  assert.deepEqual(events, ['zipped', 'finish']);
  assert.equal(stream.corked, true);

  const archive = writer.stream.read();
  assert.ok(archive);
  const files = unzipSync(archive);
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<row r="1"/);
  assert.match(xml, /<row r="2"/);
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(archive);
    const loadedSheet = loaded.getWorksheet('Rows');
    assert.equal(loadedSheet.getCell('A1').value, 'ordinary');
    assert.equal(loadedSheet.getCell('A2').value, 42);
  }
}

for (const Source of libraries) {
  await check(Source, false);
  await check(Source, true);
}

console.log(`Checked worksheet stream controls across ${libraries.length} writer(s)`);
