#!/usr/bin/env node
// Usage: node test/compare-worksheet-pipe.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { Writable } from 'node:stream';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { finished } from 'node:stream/promises';
import { unzipSync } from 'fflate';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

function sink() {
  const chunks = [];
  const stream = new Writable({
    write(chunk, _encoding, done) {
      chunks.push(Buffer.from(chunk));
      done();
    },
  });
  return { stream, bytes: () => Buffer.concat(chunks) };
}

function makeSheet(Source, name) {
  const writer = new Source.stream.xlsx.WorkbookWriter();
  return { writer, sheet: writer.addWorksheet(name) };
}

async function finish(writer, sheet) {
  sheet?.commit();
  await writer.commit();
  const archive = writer.stream.read();
  assert.ok(archive);
  return { xml: Buffer.from(unzipSync(archive)['xl/worksheets/sheet1.xml']), archive };
}

const ended = (stream) => finished(stream, { cleanup: true });

async function check(Source, reference) {
  const { writer, sheet } = makeSheet(Source, 'Pipe');
  const first = sink();
  const second = sink();
  const late = sink();
  assert.equal(sheet.stream.pipe(first.stream), undefined);
  sheet.stream.pipe(second.stream);
  for (let i = 1; i <= 1800; i++) {
    sheet.addRow(['abc', i]).commit();
    if (i === 1100) sheet.stream.pipe(late.stream);
  }
  if (reference) assert.ok(first.bytes().length > 0);
  else assert.equal(first.bytes().length, 0);
  const { xml, archive } = await finish(writer, sheet);
  await Promise.all([first.stream, second.stream, late.stream].map(ended));
  assert.deepEqual(first.bytes(), xml);
  assert.deepEqual(second.bytes(), xml);
  const offset = xml.length - late.bytes().length;
  assert.equal(offset, 65536);
  assert.deepEqual(late.bytes(), xml.subarray(offset));
  assert.equal(first.stream.writableEnded, true);
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(archive);
    assert.equal(loaded.getWorksheet('Pipe').getCell('A1').value, 'abc');
    assert.equal(loaded.getWorksheet('Pipe').getCell('B1800').value, 1800);
  }

  const controls = makeSheet(Source, 'Controls');
  const detached = sink();
  controls.sheet.stream.pipe(detached.stream);
  assert.equal(controls.sheet.stream.unpipe(detached.stream), undefined);
  const corked = sink();
  controls.sheet.stream.pipe(corked.stream);
  controls.sheet.stream.cork();
  for (let i = 0; i < 1400; i++) controls.sheet.addRow(['corked', i]).commit();
  if (reference) assert.equal(corked.bytes().length, 0);
  const observer = sink();
  controls.sheet.stream.pipe(observer.stream);
  controls.sheet.stream.unpipe();
  controls.sheet.stream.uncork();
  for (let i = 1400; i < 1800; i++) controls.sheet.addRow(['tail', i]).commit();
  const { xml: controlXml, archive: controlArchive } = await finish(controls.writer);
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(controlArchive);
    assert.equal(loaded.getWorksheet('Controls').getCell('B1800').value, 1799);
  }
  await Promise.all([corked.stream, observer.stream].map(ended));
  assert.equal(detached.bytes().length, 0);
  assert.deepEqual(corked.bytes(), controlXml);
  assert.deepEqual(observer.bytes(), controlXml);
  assert.equal(detached.stream.writableEnded, false);
  detached.stream.destroy();

  const flushed = makeSheet(Source, 'After');
  const tail = sink();
  flushed.sheet.addRow(['early']).commit();
  flushed.sheet.stream.uncork();
  flushed.sheet.stream.pipe(tail.stream);
  flushed.sheet.addRow(['late']).commit();
  const { xml: flushedXml, archive: flushedArchive } = await finish(flushed.writer);
  await ended(tail.stream);
  const start = flushedXml.indexOf('<row r="2"');
  assert.ok(start > 0);
  assert.deepEqual(tail.bytes(), flushedXml.subarray(start));
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(flushedArchive);
    assert.equal(loaded.getWorksheet('After').getCell('A1').value, 'early');
    assert.equal(loaded.getWorksheet('After').getCell('A2').value, 'late');
  }
}

for (const Source of libraries) await check(Source, Source === ExcelJS);
console.log(`Checked worksheet piping across ${libraries.length} writer(s)`);
