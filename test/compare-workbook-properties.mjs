#!/usr/bin/env node
// Compare workbook property replacement and 1904 date calendar behavior.
// Usage: node test/compare-workbook-properties.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, (await import('@thegu/excelts')).default];
const timestamp = new Date('2024-01-02T03:04:05Z');

function serial(bytes) {
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  const value = Number(xml.match(/<c\b[^>]*r="A1"[^>]*>\s*<v>([^<]+)/)?.[1]);
  assert.ok(Number.isFinite(value), 'expected numeric date serial in A1');
  return value;
}

function checkSerial(actual, expected) {
  assert.ok(
    actual >= expected && actual < expected + 1,
    `${actual} is outside serial day ${expected}`,
  );
}

async function bytesFor(Writer, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  const properties = { date1904: true };
  book.properties = properties;
  assert.equal(book.properties, properties);
  const sheet = book.addWorksheet('Dates');
  if (streaming) sheet.addRow([timestamp]).commit();
  else sheet.getCell('A1').value = timestamp;
  if (streaming) {
    await book.commit();
    assert.equal(book.properties, properties);
    return book.stream.read();
  }
  const bytes = await book.xlsx.writeBuffer();
  assert.equal(book.properties, properties);
  return bytes;
}

async function streamRead(Reader, bytes, date1904) {
  const input = Reader === ExcelJS ? metadataFirst(bytes) : bytes;
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([input]), {
    worksheets: 'emit',
    sharedStrings: 'cache',
    styles: 'cache',
  });
  const prior = { date1904: false };
  reader.properties = prior;
  let date;
  for await (const sheet of reader) {
    for await (const row of sheet) date = row.getCell(1).value;
  }
  assert.deepEqual(date, timestamp);
  assert.notEqual(reader.properties, prior, 'stream read must replace properties');
  if (Reader === ExcelJS)
    assert.equal(
      reader.properties.date1904,
      undefined,
      'ExcelJS streaming reader may not expose date1904 directly',
    );
  else assert.equal(reader.properties.date1904, date1904);
  assert.equal(prior.date1904, false);
}

let writerCases = 0;
let transfers = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await bytesFor(Writer, streaming);
    const expected = streaming && Writer === ExcelJS ? 45293 : 43831;
    checkSerial(serial(bytes), expected);
    writerCases++;
    const date1904 = expected === 43831;
    for (const Reader of libraries) {
      const book = new Reader.Workbook();
      const prior = { date1904: false };
      book.properties = prior;
      await book.xlsx.load(bytes);
      assert.notEqual(book.properties, prior, `${Reader.name} load must replace properties`);
      checkSerial(serial(await book.xlsx.writeBuffer()), expected);
      assert.deepEqual(book.getWorksheet('Dates').getCell('A1').value, timestamp);
      assert.equal(prior.date1904, false);
      assert.equal(book.properties.date1904, date1904);
      await streamRead(Reader, bytes, date1904);
      transfers++;
    }
  }
}
console.log(
  `Verified ${writerCases} writer cases and ${transfers} document/stream reader transfers`,
);
