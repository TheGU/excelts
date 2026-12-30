#!/usr/bin/env node
// Compare CSV output option capture and bytes with ExcelJS 4.4.0.
// Usage: node test/compare-csv-output-options.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Writable } from 'node:stream';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { mkdtemp, readFile, rm } from 'node:fs/promises';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
const operations = ['writeBuffer', 'write', 'writeFile'];

async function output(book, method, options, path) {
  if (method === 'writeBuffer') return Buffer.from(await book.csv.writeBuffer(options));
  if (method === 'writeFile') {
    await book.csv.writeFile(path, options);
    return readFile(path);
  }
  const chunks = [];
  await book.csv.write(
    new Writable({
      write(chunk, _encoding, done) {
        chunks.push(Buffer.from(chunk));
        done();
      },
    }),
    options,
  );
  return Buffer.concat(chunks);
}

async function run(Lib, method, kind, path) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.addRow([new Date('2020-01-02T03:04:05Z'), 'first']);
  sheet.getRow(3).values = [new Date('2021-06-07T08:09:10Z'), 'last'];
  const reads = [];
  let format = 'YYYY';
  let includeRows = true;
  const options = {
    get dateFormat() {
      reads.push('format');
      return format;
    },
    get dateUTC() {
      reads.push('utc');
      return true;
    },
    get map() {
      reads.push('map');
      if (kind !== 'map') return undefined;
      return (value) => {
        includeRows = false;
        return value instanceof Date ? 'mapped' : value;
      };
    },
    get includeEmptyRows() {
      reads.push('gaps');
      return includeRows;
    },
    formatterOptions: {
      transform(row) {
        if (kind === 'transform') {
          format = 'MM';
          includeRows = false;
          options.formatterOptions.writeBOM = true;
          options.formatterOptions.includeEndRowDelimiter = true;
        }
        return row;
      },
    },
  };
  const gaps = Lib === ExcelJS ? ['gaps', 'gaps'] : ['gaps'];
  const expected =
    kind === 'map'
      ? ['mapped,first\n\nmapped,last', 'mapped,first\nmapped,last']
      : ['2020,first\n\n2021,last', '\ufeff01,first\n06,last\n'];
  for (const text of expected) {
    reads.length = 0;
    const data = await output(book, method, options, path);
    assert.deepEqual(data, Buffer.from(text), method + ' ' + kind);
    assert.deepEqual(reads, ['format', 'utc', 'map', ...gaps]);
  }
}

const dir = await mkdtemp(join(tmpdir(), 'excelts-csv-options-'));
try {
  for (const lib of libraries)
    for (const method of operations)
      for (const kind of ['map', 'transform']) await run(lib, method, kind, join(dir, 'data.csv'));
} finally {
  await rm(dir, { recursive: true, force: true });
}
console.log(
  `Verified 12 CSV outputs per library across buffers, streams and files with ${libraries.length} libraries`,
);
