#!/usr/bin/env node
// Usage: node test/compare-memory-controls.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Writable } from 'node:stream';
import { finished } from 'node:stream/promises';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const libraries = [ref('exceljs')];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const deadline = 15000;
const rowCount = 130;
const payload = 'a'.repeat(2048);

function within(promise, label) {
  let timer;
  return Promise.race([
    promise,
    new Promise((_, reject) => {
      timer = setTimeout(
        () => reject(new Error(`${label}: exceeded ${deadline}ms deadline`)),
        deadline,
      );
    }),
  ]).finally(() => clearTimeout(timer));
}

function writeRows(writer) {
  const sheet = writer.addWorksheet('Rows');
  for (let i = 1; i <= rowCount; i++) sheet.addRow([i, payload]).commit();
}

async function checkRows(bytes, label) {
  for (const Reader of libraries) {
    const loaded = await within(new Reader.Workbook().xlsx.load(bytes), `${label}: reader load`);
    const sheet = loaded.getWorksheet('Rows');
    const reader = Reader === libraries[0] ? 'ExcelJS' : 'ExcelTS';
    assert.equal(sheet.rowCount, rowCount, `${label}: ${reader} row count`);
    assert.equal(sheet.getCell('A130').value, 130, `${label}: ${reader} final index`);
    assert.equal(sheet.getCell('B130').value, payload, `${label}: ${reader} final payload`);
  }
}

async function exercise(Source, mode) {
  const writer = new Source.stream.xlsx.WorkbookWriter({
    useStyles: false,
    useSharedStrings: false,
    zip: { store: true },
  });
  const stream = writer.stream;
  assert.equal(stream.bufSize, 1024 * 1024);
  assert.equal(stream.batch, false);
  assert.equal(stream.corked, false, `${mode}: starts uncorked`);
  const observed = [];
  stream.prependListener('data', (chunk) => {
    assert.ok(Buffer.isBuffer(chunk), `${mode}: data chunks remain binary`);
    observed.push(Buffer.from(chunk));
  });
  assert.equal(stream.encoding, null, `${mode}: encoding starts unset`);
  let sinkBytes;
  let sinkDone;
  if (mode === 'piped') {
    const parts = [];
    const sink = new Writable({
      write(chunk, encoding, callback) {
        parts.push(Buffer.from(chunk));
        callback();
      },
    });
    sinkDone = finished(sink);
    sink.on('finish', () => {
      sinkBytes = Buffer.concat(parts);
    });
    stream.pipe(sink);
  }

  stream.cork();
  stream.cork();
  stream.uncork();
  assert.equal(stream.corked, false, `${mode}: one uncork clears boolean cork state`);
  writeRows(writer);
  stream.setEncoding('hex');
  assert.equal(stream.encoding, 'hex', `${mode}: encoding label`);
  stream.cork();
  assert.equal(stream.corked, true, `${mode}: cork sets true`);
  await within(writer.commit(), `${mode}: writer commit`);
  assert.equal(stream.bufSize, 1024 * 1024);
  assert.equal(stream.batch, false);
  assert.equal(stream.corked, true, `${mode}: commit retains final cork state`);
  if (mode === 'piped') await within(sinkDone, `${mode}: piped sink finish`);

  const snapshot = mode === 'piped' ? sinkBytes : stream.toBuffer();
  assert.ok(Buffer.isBuffer(snapshot), `${mode}: archive snapshot remains binary`);
  assert.ok(snapshot.length > rowCount * 2048, `${mode}: stored archive contains large rows`);
  if (mode === 'piped') {
    assert.equal(observed.length, 0, `${mode}: early pipe drains source without data events`);
    assert.equal(stream.toBuffer()?.length ?? 0, 0, `${mode}: source buffer is drained`);
  } else {
    const read = stream.read();
    assert.ok(Buffer.isBuffer(read), `${mode}: read returns Buffer despite setEncoding`);
    assert.deepEqual(read, snapshot, `${mode}: read matches snapshot`);
    assert.deepEqual(
      Buffer.concat(observed),
      snapshot,
      `${mode}: prepended data listener sees archive`,
    );
  }
  await checkRows(snapshot, mode);
}

for (const Source of libraries) {
  await exercise(Source, 'corked');
  await exercise(Source, 'piped');
}
console.log(`Checked memory stream controls with ${libraries.length} writer(s)`);
