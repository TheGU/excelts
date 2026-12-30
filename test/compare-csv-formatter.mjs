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
  ['ragged hidden', { headers: ['x', 'y'], writeHeaders: false }, [['a'], ['a', 'b', 'c']]],
  [
    'projected hidden',
    { headers: ['y', 'x'], writeHeaders: false, transform: ([x, y]) => ({ x, y }) },
    [[1, 2]],
  ],
  [
    'hidden quote keys',
    { headers: true, writeHeaders: false, quoteHeaders: true, quoteColumns: { y: true } },
    [
      ['x', 'y'],
      [1, 2, 3],
    ],
  ],
  [
    'implicit quote keys',
    { quoteColumns: { x: true } },
    [
      ['x', 'y'],
      [1, 2, 3],
    ],
  ],
  [
    'implicit numeric key',
    { quoteColumns: { 0: true } },
    [
      ['x', 'y'],
      [1, 2, 3],
    ],
  ],
  [
    'empty hidden headers',
    {
      headers: ['a', 'b'],
      writeHeaders: false,
      alwaysWriteHeaders: true,
      includeEndRowDelimiter: true,
      writeBOM: true,
    },
    [],
  ],
  ['pipe', {}, [['a|b', 'x']]],
  ['mapped NUL', { transform: (_) => ['x\0y', 'z'] }, [['a']]],
  [
    'filtered BOM',
    { transform: (_) => null, writeBOM: true, includeEndRowDelimiter: true },
    [['a']],
  ],
  ['multiple delimiter characters', { rowDelimiter: '!?' }, [['c!d', 'e?', 'f|', 'g']]],
  [
    'inferred booleans',
    { headers: true, quoteHeaders: true },
    [
      [true, false],
      ['a', 'b', 'c'],
    ],
  ],
  [
    'sparse columns',
    { quoteColumns: true },
    [
      [null, 'b', null, 'd'],
      [1, null, 3],
    ],
  ],
  [
    'sparse inferred headers',
    { headers: true, quoteHeaders: true, quoteColumns: true },
    [
      [null, 'b', null, 'd'],
      [1, null, 3],
    ],
  ],
  [
    'literal tokens',
    { delimiter: '::', quote: 'xx', escape: 'zz' },
    [['a:b', 'xx', 'row', 'plain']],
  ],
  ['object mode enabled', { objectMode: true }, [['a', 'b']]],
  ['empty byte mode', { objectMode: false }, []],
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
  const invalid = new lib.Workbook();
  invalid.addWorksheet().addRow(['x', 'y']);
  let maps = 0,
    transforms = 0;
  await assert.rejects(
    invalid.csv.writeBuffer({
      map(value) {
        maps++;
        return value;
      },
      formatterOptions: {
        objectMode: false,
        transform(row) {
          transforms++;
          return row;
        },
      },
    }),
    { name: 'TypeError', code: 'ERR_INVALID_ARG_TYPE' },
  );
  assert.deepEqual([maps, transforms], [2, 0]);
  await assert.rejects(
    new lib.Workbook().csv.writeBuffer({ formatterOptions: { alwaysWriteHeaders: true } }),
    /headers/i,
  );
  const literal = new lib.Workbook();
  literal.addWorksheet().addRow(['a.b', 'v,w', 'x']);
  result.punctuation = Buffer.from(
    await literal.csv.writeBuffer({ formatterOptions: { quote: '.' } }),
  );
  return result;
}

const reference = await probe(ExcelJS);
const actual = await probe(await import('@thegu/excelts'));
for (const [name] of cases) assert.deepEqual(actual[name], reference[name], name);
assert.deepEqual(reference.punctuation, Buffer.from('........,.v,w.,x'));
assert.deepEqual(actual.punctuation, Buffer.from('.a..b.,.v,w.,x'));
console.log(
  `Matched ${cases.length} CSV formatter byte cases and two errors. Dot quotes are literal in ExcelTS.`,
);
