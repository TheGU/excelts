#!/usr/bin/env node
// Usage: node test/compare-memory-events.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const libraries = [ref('exceljs')];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

async function exercise(Source, mode) {
  const writer = new Source.stream.xlsx.WorkbookWriter();
  const stream = writer.stream;
  const data = [];
  const events = [];
  let buffered = 0;
  let readable = 0;
  let skipped;
  function state(expected) {
    assert.equal(stream.isPaused(), expected, mode);
    assert.equal(stream.paused, expected, mode);
  }
  state(false);
  stream.prependListener('data', (chunk) => {
    events.push('data');
    assert.equal(stream.toBuffer()?.length ?? 0, buffered, 'data precedes storage');
    data.push(Buffer.from(chunk));
    if (mode === 'mid-write' && data.length === 1) stream.pause();
  });
  stream.prependListener('readable', () => {
    events.push('readable');
    readable++;
    const bytes = stream.toBuffer();
    assert.ok(bytes.length > buffered, 'readable follows storage');
    if (mode === 'mid-write' && readable === 2) {
      state(true);
      skipped = bytes.subarray(buffered);
      stream.resume();
    }
    buffered = bytes.length;
  });
  stream.on('finish', () => events.push('finish'));
  writer.addWorksheet('Rows').addRow(['Report', 7]).commit();
  if (mode === 'paused' || mode === 'resumed') {
    stream.pause();
    state(true);
    if (mode === 'resumed') stream.resume();
  }
  state(mode === 'paused');
  await writer.commit();
  state(mode === 'paused');
  const snapshot = Buffer.from(stream.toBuffer());
  assert.ok(readable > 2);
  const expected = [];
  for (let i = 1; i <= readable; i++) {
    if (mode !== 'paused' && !(mode === 'mid-write' && i === 2)) expected.push('data');
    expected.push('readable');
  }
  assert.deepEqual(events, [...expected, 'finish'], mode);
  if (mode === 'mid-write') data.splice(1, 0, skipped);
  if (mode !== 'paused') assert.deepEqual(Buffer.concat(data), snapshot, mode);
  assert.ok(snapshot.length > 0, `${mode}: buffered archive`);
  const files = unzipSync(snapshot);
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  assert.match(xml, /Report/);
  assert.match(xml, />7</);
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(snapshot);
    assert.equal(loaded.getWorksheet('Rows').getCell('A1').value, 'Report');
    assert.equal(loaded.getWorksheet('Rows').getCell('B1').value, 7);
  }
  const read = stream.read();
  assert.deepEqual(Buffer.from(read), snapshot, `${mode}: read matches buffered snapshot`);
}

for (const Source of libraries) {
  for (const mode of ['initial', 'paused', 'resumed', 'mid-write']) await exercise(Source, mode);
}
console.log(`Checked four memory stream states across ${libraries.length} writer(s)`);
