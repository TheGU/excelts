#!/usr/bin/env node
// Usage: node test/compare-live-output.mjs /tmp/excelts-reference [--reference]
// Compare when the streaming writers deliver bytes, and what both readers find in them.
import assert from 'node:assert/strict';
import { randomBytes } from 'node:crypto';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { PassThrough, Readable, Writable } from 'node:stream';
import { finished } from 'node:stream/promises';
import { setImmediate as turn } from 'node:timers/promises';
import { unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const libraries = [ref('exceljs')];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
const nameOf = (Library) => (Library === libraries[0] ? 'ExcelJS' : 'ExcelTS');

const rowCount = 1500;
const text = Array.from({ length: rowCount }, () => randomBytes(600).toString('base64'));
const outline = [
  ['First', rowCount],
  ['Second', rowCount],
];

// ExcelJS compresses on other threads, so wait for a condition and not for a time.
async function until(condition) {
  const deadline = Date.now() + 60000;
  while (!condition()) {
    assert.ok(Date.now() < deadline, 'No bytes were delivered');
    await turn();
  }
}

async function produce(Writer, destination) {
  const label = nameOf(Writer) + ' to ' + destination;
  const chunks = [];
  const size = () => chunks.reduce((total, chunk) => total + chunk.length, 0);
  const sink = new Writable({
    write(chunk, _encoding, done) {
      chunks.push(Buffer.from(chunk));
      done();
    },
  });
  const done = finished(sink);
  const writer = new Writer.stream.xlsx.WorkbookWriter(
    destination === 'stream' ? { stream: sink } : {},
  );
  if (destination === 'pipe') writer.stream.pipe(sink);
  const entries = [];
  writer.zip.on('entry', ({ name }) => entries.push(name));
  await until(size);
  assert.equal(Buffer.concat(chunks).readUInt32LE(0), 0x04034b50, label);

  // Both sheets stay open. Only the first one can leave the process.
  const sheets = outline.map(([name]) => writer.addWorksheet(name));
  const delivered = [];
  for (let from = 0; from < rowCount; from += 500) {
    const before = size();
    for (let n = from; n < from + 500; n++)
      for (const sheet of [...sheets].reverse()) sheet.addRow([n + 1, text[n]]).commit();
    // Base64 text keeps at least three quarters of its size when compressed.
    await until(() => size() > before + 250000);
    delivered.push(size());
  }
  assert.ok(!entries.includes('xl/worksheets/sheet1.xml'), label);
  sheets[1].commit();
  sheets[0].commit();
  await until(
    () => entries.includes('xl/worksheets/sheet2.xml') && size() === writer.zip.pointer(),
  );
  const beforeCommit = size();
  await writer.commit();
  await done;
  const bytes = Buffer.concat(chunks);
  // Styles, workbook and metadata parts are all that is left.
  assert.ok(beforeCommit > bytes.length - 6000, `${label}: ${beforeCommit} of ${bytes.length}`);
  assert.ok(delivered.at(-1) < bytes.length * 0.6, `${label}: the second sheet waits`);
  assert.deepEqual(
    entries.filter((name) => name.startsWith('xl/worksheets/')),
    ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml'],
  );
  assert.deepEqual([...entries].sort(), Object.keys(unzipSync(bytes)).sort());
  const xml = Buffer.from(unzipSync(bytes)['xl/worksheets/sheet1.xml']).toString();
  assert.doesNotMatch(xml, /<dimension/, label);
  return bytes;
}

async function check(Reader, bytes) {
  const book = await new Reader.Workbook().xlsx.load(bytes);
  assert.deepEqual(
    book.worksheets.map((sheet) => [sheet.name, sheet.rowCount]),
    outline,
  );
  for (const sheet of book.worksheets)
    for (const n of [1, 500, 501, rowCount])
      assert.deepEqual(sheet.getRow(n).values.slice(1), [n, text[n - 1]]);

  const seen = [];
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([bytes]), {
    worksheets: 'emit',
    sharedStrings: 'cache',
  });
  for await (const sheet of reader) {
    let rows = 0;
    for await (const row of sheet) {
      rows++;
      assert.equal(row.getCell(2).value, text[row.number - 1]);
    }
    seen.push(rows);
  }
  assert.deepEqual(seen, [rowCount, rowCount]);
}

// A copy attached after the first byte is broken in ExcelJS. ExcelTS refuses it.
async function lateCopy(Writer) {
  const writer = new Writer.stream.xlsx.WorkbookWriter();
  await until(() => writer.zip.pointer() > 0);
  const copy = new PassThrough();
  const chunks = [];
  copy.on('data', (chunk) => chunks.push(chunk));
  if (Writer !== libraries[0]) {
    assert.throws(() => writer.zip.pipe(copy), /already started/);
    return;
  }
  writer.zip.pipe(copy);
  writer.addWorksheet('Rows').addRow([1]).commit();
  await writer.commit();
  assert.throws(() => unzipSync(Buffer.concat(chunks)));
}

let transfers = 0;
for (const Writer of libraries) {
  for (const destination of ['stream', 'pipe']) {
    const bytes = await produce(Writer, destination);
    for (const Reader of libraries) {
      await check(Reader, bytes);
      transfers++;
    }
  }
  await lateCopy(Writer);
}
console.log(`Checked delivery before commit and ${transfers} writer-reader transfers`);
