#!/usr/bin/env node
// Compare base Node stream inputs and outputs for XLSX and CSV.
// Usage: node test/compare-base-streams.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { PassThrough, Readable, Writable } from 'node:stream';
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
const formats = [
  ['xlsx', { useSharedStrings: false }, { ignoreNodes: ['dataValidations'] }],
  ['csv', { formatterOptions: { delimiter: '|' } }, { parserOptions: { delimiter: '|' } }],
];
let transfers = 0;
let followups = 0;

function workbook(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data').addRow(['name', 'count']);
  book.getWorksheet('Data').addRow(['alpha', 7]);
  book.getWorksheet('Data').getCell('B2').dataValidation = {
    type: 'whole',
    operator: 'greaterThan',
    formulae: [0],
  };
  return book;
}

function sink() {
  const chunks = [];
  const output = new Writable({
    write(chunk, _encoding, done) {
      chunks.push(Buffer.from(chunk));
      setImmediate(done);
    },
  });
  return { output, bytes: () => Buffer.concat(chunks) };
}

function assertRows(sheet, label) {
  assert.deepEqual(
    [
      sheet.getCell('A1').value,
      sheet.getCell('B1').value,
      sheet.getCell('A2').value,
      sheet.getCell('B2').value,
    ],
    ['name', 'count', 'alpha', 7],
    label,
  );
}

async function read(Lib, format, source, options) {
  const book = new Lib.Workbook();
  await book[format].read(source, options);
  const sheet = book.getWorksheet(1);
  assertRows(sheet, format);
  if (format === 'xlsx')
    assert.equal(sheet.getCell('B2').dataValidation?.type, options ? undefined : 'whole');
  return book;
}

for (const [format, settings, parser] of formats) {
  for (const configured of [false, true]) {
    const writeOptions = configured ? settings : undefined;
    const readOptions = configured ? parser : undefined;
    for (const Writer of libraries) {
      const book = workbook(Writer);
      const { output, bytes } = sink();
      await book[format].write(output, writeOptions);
      if (Writer !== ExcelJS) assert.equal(output.writableFinished, true);
      await finished(output);
      const buffer = bytes();
      if (format === 'csv')
        assert.equal(buffer.toString().split(/\r?\n/)[0], configured ? 'name|count' : 'name,count');
      for (const Reader of libraries) {
        const copy = await read(Reader, format, Readable.from([buffer]), readOptions);
        const next = sink();
        await copy[format].write(next.output, writeOptions);
        await finished(next.output);
        await read(Writer, format, Readable.from([next.bytes()]), readOptions);
        followups++;
      }
      const transfer = new PassThrough();
      await Promise.all([
        read(Writer, format, transfer, readOptions),
        book[format].write(transfer, writeOptions),
      ]);
      transfers++;
    }
  }
}

console.log(
  `Verified ${transfers} duplex transfers and ${followups} round trips through separate inputs and outputs`,
);
