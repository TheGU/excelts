#!/usr/bin/env node
// Compare CSV formatter bytes with pinned ExcelJS 4.4.0.
// Usage: node test/compare-csv-formatter.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');

const cases = [
  ['explicit headers', { headers: ['Name', 'Note'] }, [['Ada', 'hello']]],
  [
    'explicit headers written',
    { headers: ['Name', 'Note'], writeHeaders: true },
    [['Ada', 'hello']],
  ],
  [
    'inferred headers',
    { headers: true },
    [
      ['Name', 'Note'],
      ['Ada', 'hello'],
    ],
  ],
  ['headers disabled', { headers: false }, [['Ada', 'hello']]],
  ['forced quote columns', { quoteColumns: true }, [['Ada', 'a,b']]],
  [
    'forced quote headers',
    { headers: true, quoteHeaders: true },
    [
      ['Name', 'Note'],
      ['Ada', 'hello'],
    ],
  ],
  [
    'quote column array',
    { headers: ['Name', 'Note'], quoteColumns: [true, false] },
    [['Ada', 'a,b']],
  ],
  [
    'quote column map',
    { headers: ['Name', 'Note'], quoteColumns: { Name: true } },
    [['Ada', 'hello']],
  ],
  ['custom quote and escape', { quote: "'", escape: '\\' }, [[`a'b`, 'c,d']]],
  [
    'custom row delimiter',
    { rowDelimiter: '\r\n' },
    [
      ['one', 'two'],
      ['three', 'four'],
    ],
  ],
  ['empty sheet headers', { headers: ['Name', 'Note'], alwaysWriteHeaders: true }, []],
  ['suppressed headers', { headers: ['Name', 'Note'], writeHeaders: false }, [['Ada', 'hello']]],
  [
    'inferred headers suppressed',
    { headers: true, writeHeaders: false },
    [
      ['Name', 'Note'],
      ['Ada', 'hello'],
    ],
  ],
  [
    'explicit headers matching row',
    { headers: ['Name', 'Note'] },
    [
      ['Name', 'Note'],
      ['Ada', 'hello'],
    ],
  ],
  ['ragged arrays', { headers: ['a', 'b'] }, [['c'], ['d', 'e', 'f']]],
  ['empty sheet BOM', { writeBOM: true, headers: ['a'], alwaysWriteHeaders: true }, []],
  ['empty sheet delimiter', { includeEndRowDelimiter: true }, []],
  ['quote disabled', { quote: false }, [['a,b', '"hi"']]],
  [
    'custom record separator',
    { rowDelimiter: '||' },
    [
      ['a|b', 'c||d'],
      ['a,b', 'hi'],
    ],
  ],
  ['BOM', { writeBOM: true }, [['plain', 'text']]],
];

async function probe(lib) {
  const result = {};
  for (const [name, formatterOptions, rows] of cases) {
    const wb = new lib.Workbook();
    const ws = wb.addWorksheet('Data');
    for (const values of rows) ws.addRow(values);
    result[name] = Buffer.from(await wb.csv.writeBuffer({ formatterOptions }));
  }
  return result;
}

const reference = await probe(ExcelJS);
const actual = await probe(await import('excelts'));
const knownDifferences = {
  'suppressed headers': ['Ada,hello', 'Name,Note\nAda,hello'],
  'empty sheet BOM': ['a', '\ufeffa'],
  'empty sheet delimiter': ['\n', ''],
  'custom record separator': ['"a|b","c||d"||"a,b",hi', 'a|b,"c||d"||"a,b",hi'],
};
for (const [name] of cases) {
  const expected = knownDifferences[name];
  if (expected) {
    assert.deepEqual(reference[name], Buffer.from(expected[0]), 'ExcelJS ' + name);
    assert.deepEqual(actual[name], Buffer.from(expected[1]), 'ExcelTS ' + name);
  } else assert.deepEqual(actual[name], reference[name], name);
}
console.log(
  `Checked ${cases.length} CSV formatter cases with ${Object.keys(knownDifferences).length} differences`,
);
