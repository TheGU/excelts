#!/usr/bin/env node
// Compare CSV parser option capture and reuse with ExcelJS 4.4.0.
// Usage: node test/compare-csv-parser-options.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const text = '# note,ignored\n Name , "City, UTF-8" \n a ,"München"\n\n c ,"東京"\n';
const expected = [
  ['Name', 'City, UTF-8'],
  ['a', 'München'],
  ['c', '東京'],
];
const reused = [
  ['# note', 'ignored'],
  [' Name ', ' "City', ' UTF-8" '],
  [' a ', '"München"'],
  [],
  [' c ', '"東京"'],
];
const snapshot = (sheet) =>
  Array.from({ length: sheet.rowCount }, (_, i) => sheet.getRow(i + 1).values.slice(1));

async function run(Lib, split) {
  const book = new Lib.Workbook();
  const counts = {};
  const hit = (name) => {
    counts[name] = (counts[name] ?? 0) + 1;
  };
  const state = {
    trim: true,
    ltrim: false,
    rtrim: false,
    headers: false,
    ignoreEmpty: true,
    quote: '"',
    delimiter: ',',
    comment: '#',
  };
  const parser = {};
  for (const key of Object.keys(state)) {
    Object.defineProperty(parser, key, {
      enumerable: true,
      get() {
        hit(key);
        return state[key];
      },
    });
  }
  let changed = false;
  const map = (value) => {
    if (!changed) {
      changed = true;
      Object.assign(state, { trim: false, ignoreEmpty: false, quote: false, comment: undefined });
    }
    return value;
  };
  const options = {
    get parserOptions() {
      hit('parserOptions');
      return parser;
    },
    get map() {
      hit('map');
      return map;
    },
  };
  const chunks = split ? [...Buffer.from(text)].map((b) => Buffer.from([b])) : [text];
  for (const [index, rows] of [expected, reused].entries()) {
    const sheet = await book.csv.read(Readable.from(chunks), options);
    assert.deepEqual(snapshot(sheet), rows, `read ${index + 1} split=${split}`);
    for (const key of ['map', 'parserOptions', ...Object.keys(state)]) {
      assert.equal(counts[key], index + 1, `${key} reads split=${split}`);
    }
  }
  const xlsx = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(xlsx);
    assert.deepEqual(loaded.worksheets.map(snapshot), [expected, reused]);
  }
}

for (const split of [false, true]) {
  for (const Lib of libraries) await run(Lib, split);
}
console.log(
  `Verified parser option capture, mutation, reuse and ${2 * libraries.length ** 2} XLSX transfers for ordinary and split UTF-8 streams`,
);
