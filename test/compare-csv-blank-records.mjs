#!/usr/bin/env node
// Compare blank CSV records, mapper calls and row positions with ExcelJS 4.4.0.
// Usage: node test/compare-csv-blank-records.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable } from 'node:stream';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

const cases = [
  ['space-only terminated row', ['  \n1,2\n3,4']],
  ['empty terminated row', ['\n1,2\n3,4']],
  ['tab-only terminated row', ['\t \t\n1,2\n3,4']],
  ['unterminated final spaces after sentinel', ['1,2\n   ']],
  ['spaces before first delimiter', ['   ,tail\n1,2\n3,4']],
  ['later whitespace field stays literal', ['head,   ,tail\n1,2\n3,4']],
  ['quoted whitespace and quoted empty', ['"   ","",tail\n1,2\n3,4']],
  ['split CRLF blank record', ['  \r', '\n1,2\r', '\n3,4']],
  ['split CRLF with quoted fields', ['" ",""\r', '\n1,2\r', '\n3,4']],
];

function rowsOf(sheet) {
  return Array.from({ length: sheet.rowCount }, (_, index) => {
    const values = sheet.getRow(index + 1).values;
    return values.slice(1);
  });
}

async function inspect(Lib, chunks, mapped, parserOptions) {
  const calls = [];
  const options = mapped
    ? {
        map(value, index, row) {
          calls.push({ value, index, row: row.slice() });
          return value;
        },
      }
    : {};
  const workbook = new Lib.Workbook();
  const sheet = await workbook.csv.read(Readable.from(chunks), { ...options, parserOptions });
  const rows = rowsOf(sheet);
  if (!parserOptions) {
    const bytes = await workbook.xlsx.writeBuffer();
    for (const [label, Reader] of libraries) {
      const reloaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(rowsOf(reloaded.getWorksheet(sheet.name)), rows, label + ' XLSX reload');
    }
  }
  return { rows, calls };
}

for (const [name, chunks] of cases) {
  // ExcelJS reads a field of only whitespace as 0. ExcelTS keeps its text.
  const raw = await inspect(ExcelJS, chunks, true);
  if (ExcelTS) assert.deepEqual(await inspect(ExcelTS, chunks, true), raw, name);
  const expected = await inspect(ExcelJS, chunks, false);
  if (!ExcelTS) continue;
  const rows = expected.rows.map((row, i) =>
    row.map((value, j) => (value === 0 && !raw.rows[i][j].trim() ? raw.rows[i][j] : value)),
  );
  assert.deepEqual(await inspect(ExcelTS, chunks, false), { ...expected, rows }, name);
}

const lines = [
  '',
  '\t',
  ' ',
  '\u00a0',
  '\u3000',
  '  ,',
  '  ,x,  ',
  'x,  ,y',
  ' x ',
  ' x,',
  'x\t',
  '""',
  '"  "',
  '  ""',
  '1',
  ' ,',
  'a,',
  'a,,',
  ' a ',
  '    #a',
  '  \t3',
  '\t1',
];
const settings = [
  {},
  { delimiter: '\t' },
  { trim: true },
  { ignoreEmpty: true },
  { comment: '#' },
  { quote: false },
];
let combinations = 0;
for (const line of lines) {
  for (const ending of ['\n', '\r\n', '\r', '']) {
    const chunks = [line, ending, ending ? 'end' : ''].filter(Boolean);
    for (const options of settings) {
      const expected = await inspect(ExcelJS, chunks, true, options);
      if (ExcelTS)
        assert.deepEqual(
          await inspect(ExcelTS, chunks, true, options),
          expected,
          JSON.stringify({ line, ending, options }),
        );
      combinations++;
    }
  }
}
console.log(
  `Verified ${cases.length} blank-record cases with default and mapped XLSX reloads and ${combinations} parser combinations`,
);
