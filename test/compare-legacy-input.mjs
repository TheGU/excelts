#!/usr/bin/env node
// Compare legacy readable Node stream inputs with ExcelJS 4.4.0.
// Usage: node test/compare-legacy-input.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Stream, Writable } from 'node:stream';
import { finished } from 'node:stream/promises';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
let checks = 0;

function workbook(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').value = 'legacy stream';
  sheet.getCell('B1').value = 6;
  sheet.getCell('C1').value = 42;
  sheet.getCell('D1').value = '2020-02-03T00:00:00.000Z';
  sheet.getCell('A2').value = 'comma, pipe| and "quotes"';
  return book;
}

function legacy(chunks) {
  const input = new Stream();
  input.readable = true;
  setImmediate(() => {
    for (const chunk of chunks) input.emit('data', chunk);
    input.emit('end');
  });
  return input;
}

function sink() {
  const chunks = [];
  const output = new Writable({
    write(chunk, _encoding, done) {
      chunks.push(Buffer.from(chunk));
      done();
    },
  });
  return { output, bytes: () => Buffer.concat(chunks) };
}

function assertValues(sheet, label) {
  assert.equal(sheet.getCell('A1').value, 'legacy stream', label);
  assert.equal(sheet.getCell('B1').value, 6, label);
  assert.equal(sheet.getCell('C1').value, 42, label);
  assert.equal(sheet.getCell('D1').value, '2020-02-03T00:00:00.000Z', label);
  assert.equal(sheet.getCell('A2').value, 'comma, pipe| and "quotes"', label);
  checks++;
}

async function read(Lib, format, source, options) {
  const book = new Lib.Workbook();
  await book[format].read(source, options);
  assertValues(book.getWorksheet(1), `${Lib === ExcelJS ? 'ExcelJS' : 'ExcelTS'} ${format}`);
  return book;
}

for (const format of ['xlsx', 'csv']) {
  for (const Writer of libraries) {
    const sourceBook = workbook(Writer);
    const { output, bytes } = sink();
    await sourceBook[format].write(output);
    await finished(output);
    const data = bytes();
    const variants =
      format === 'xlsx'
        ? [
            [data, undefined],
            [Buffer.from(data.toString('base64')), { base64: true }],
          ]
        : [[data, undefined]];
    for (const [input, options] of variants) {
      for (const Reader of libraries) {
        const copy = await read(
          Reader,
          format,
          legacy([input.subarray(0, 11), input.subarray(11)]),
          options,
        );
        const next = sink();
        await copy[format].write(next.output);
        await finished(next.output);
        for (const Followup of libraries)
          await read(Followup, format, legacy([next.bytes()]), undefined);
      }
    }
  }
}
console.log(`Verified ${checks} legacy stream reads across XLSX, Base64 XLSX and CSV`);
