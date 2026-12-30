#!/usr/bin/env node
// Probe CSV parserOptions against ExcelJS 4.4.0.
// Usage: node test/compare-csv-parser.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const cases = [
  ['space before quoted field', '  "x",y', {}],
  ['space inside quoted field', '" x ",y', {}],
  ['trim', '  x  ,  " y "  ', { trim: true }],
  ['ltrim', '  x  ,  " y "  ', { ltrim: true }],
  ['rtrim', '  x  ,  " y "  ', { rtrim: true }],
  ['alternate escape', '"a\\"b",c', { escape: '\\' }],
  ['skipLines and skipped rows', 'skip,this\nhead,also\n1,2\n3,4', { skipLines: 1, skipRows: 1 }],
  ['comments', '# note\na,b\n #not-comment,c\n', { comment: '#' }],
  ['ignoreEmpty', '\n , \n1,2\n', { ignoreEmpty: true }],
  ['objectMode true', 'a,b\n1,2\n3,4', { objectMode: true }],
  ['Unicode spacing', '\u00a0" x,y "\u00a0, \t"z"\r\n', {}],
  ['mixed fields', '  x,"y",   "a""b", abc"d ', {}],
  ['skip logical lines', '#ignore\n"multi\nline",intro\na,b\nc,d', { comment: '#', skipLines: 1 }],
  ['skip nonempty records', '\n \n\n1,2\n3,4', { ignoreEmpty: true, skipLines: 1 }],
  ['quoted delimiter', 'x;  "y;z"  ;w', { delimiter: ';' }],
  ['false quote', '"left\tright"\r\n"李"\t{}', { delimiter: '\t', quote: false }],
  ['null quote', '"left\tright"\r\n"李"\t{}', { delimiter: '\t', quote: null }],
  ['empty quotes', 'x,  "",z', {}],
  ['missing quote', 'a,   "x', {}],
  ['trailing junk', 'a,  "x" z', {}],
  ['non-adjacent quotes', 'a, "x"  "y",z', {}],
];

// ExcelJS sends objects or byte buffers to a worksheet adapter expecting arrays.
// Preserve positional cells instead of copying an exception or blank rows.
const differences = [
  [
    'objectMode false',
    'a,b\n1,2\n3,4',
    { objectMode: false },
    [[], [], []],
    [
      ['a', 'b'],
      [1, 2],
      [3, 4],
    ],
  ],
  ['headers true', 'name,qty\nAda,2\n', { headers: true }, 'TypeError', [['Ada', 2]]],
  [
    'headers array',
    'Ada,2\nLin,3',
    { headers: ['name', 'qty'] },
    'TypeError',
    [
      ['Ada', 2],
      ['Lin', 3],
    ],
  ],
  [
    'renamed headers',
    'old,qty\nAda,2\n',
    { headers: ['name', 'count'], renameHeaders: true },
    'TypeError',
    [['Ada', 2]],
  ],
  [
    'strict column count',
    'a,b\n1\n',
    { headers: true, strictColumnHandling: true },
    [],
    'SyntaxError',
  ],
  [
    'discard extra columns',
    'a,b\n1,2,3\n',
    { headers: true, discardUnmappedColumns: true },
    'TypeError',
    [[1, 2]],
  ],
];

async function read(lib, text, parserOptions) {
  const book = new lib.Workbook();
  try {
    const sheet = await book.csv.read(Readable.from([text]), { parserOptions });
    return Array.from({ length: sheet.rowCount }, (_, i) => sheet.getRow(i + 1).values.slice(1));
  } catch (error) {
    if (error instanceof TypeError && error.message === 'data.map is not a function')
      return 'TypeError';
    if (error instanceof SyntaxError) return 'SyntaxError';
    if (error.message.startsWith('Parse Error:')) return 'SyntaxError';
    throw error;
  }
}

const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
for (const [name, text, options] of cases) {
  const result = await read(ExcelJS, text, options);
  if (!ExcelTS) console.log(name, result);
  else assert.deepEqual(await read(ExcelTS, text, options), result, name);
}
for (const [name, text, options, reference, expected] of differences) {
  assert.deepEqual(await read(ExcelJS, text, options), reference, name);
  if (ExcelTS) assert.deepEqual(await read(ExcelTS, text, options), expected, name);
}
if (ExcelTS)
  console.log(
    `CSV parser checks passed for ${cases.length} matches and ${differences.length} documented differences`,
  );
