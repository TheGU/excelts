#!/usr/bin/env node
// Compare literal custom date tokens in CSV with ExcelJS 4.4.0.
// Usage: node test/compare-csv-literal-tokens.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const libraries = [requireRef('exceljs')];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const date = new Date(2024, 6, 10);
const tokens = [
  'S',
  'SS',
  'SSS',
  'Y',
  'Q',
  'X',
  'x',
  'L',
  'LT',
  'LL',
  'l',
  'w',
  'ww',
  'T',
  '?',
  'µ',
];
const cases = [
  ...tokens.map((token) => ({
    format: token,
    rows: [[token, token]],
  })),
  ...tokens.flatMap((token) => [
    {
      format: `YYYY-MM-DD ${token}`,
      rows: [
        [
          `2024-07-10 ${token}`,
          ['X', 'x', 'T', '?', 'µ'].includes(token) ? date : `2024-07-10 ${token}`,
        ],
      ],
    },
    { format: `YYYY-MM-DD [${token}]`, rows: [[`2024-07-10 ${token}`, date]] },
  ]),
  { format: 'YYYY-MM-DD.[SS][Q][X]', rows: [['2024-07-10.SSQX', date]] },
  { format: 'YYYY-MM-DD.[SS]SSS', rows: [['2024-07-10.SSSSS', '2024-07-10.SSSSS']] },
  { format: 'YYYY-MM-DD[]', rows: [['2024-07-10[]', date]] },
  { format: 'YYYY-MM-DDT', rows: [['2024-07-10T', date]] },
  { format: 'YYY-MM-DD', rows: [['24Y-07-10', '24Y-07-10']] },
  {
    format: 'YYYY-MM-DD HH:mm:ss.SS',
    rows: [
      ['2024-07-10 15:24:17.SS', '2024-07-10 15:24:17.SS'],
      ['2024-07-10 15:24:17.12', '2024-07-10 15:24:17.12'],
    ],
  },
  {
    format: 'YYYY-MM-DD HH:mm:ss.[SS]',
    rows: [['2024-07-10 15:24:17.SS', new Date(2024, 6, 10, 15, 24, 17)]],
  },
  {
    format: 'YYYY-MM-DD HH:mm:ss.SSS',
    rows: [['2024-07-10 15:24:17.123', new Date(2024, 6, 10, 15, 24, 17, 123)]],
  },
  { format: 'YYYY-MM-DD.SSSS', rows: [['2024-07-10.123S', '2024-07-10.123S']] },
  { format: 'YYYY Q', rows: [['2024 Q', '2024 Q']] },
  { format: 'YYYY [Q]', rows: [['2024 Q', new Date(2024, 0, 1)]] },
  {
    format: ['YYYY-MM-DD.SS', 'YYYY-MM-DD.[SS]'],
    rows: [['2024-07-10.SS', date]],
  },
  {
    format: ['YYYY-MM-DD.[SS]', 'YYYY-MM-DD.SS'],
    rows: [['2024-07-10.SS', date]],
  },
];

async function read(lib) {
  for (const { format, rows } of cases) {
    const sheet = await new lib.Workbook().csv.read(
      Readable.from([rows.map(([input]) => `"${input}"`).join('\n')]),
      { dateFormats: Array.isArray(format) ? format : [format] },
    );
    rows.forEach(([input, expected], index) => {
      const actual = sheet.getCell(index + 1, 1).value;
      assert.deepEqual(actual, expected, `${format} with ${input}`);
    });
  }
}

async function write(lib) {
  const expected = [
    ['YYYY-MM-DD[T]HH:mm:ss[Z]', '2024-07-10T00:00:00Z'],
    ['YYYY-MM-DD[]', '2024-07-10[]'],
    ['YYYY-MM-DDS', '2024-07-10S'],
    ['YYYY-MM-DDSS', '2024-07-10SS'],
    ['YYYY-MM-DDSSS', '2024-07-10000'],
    ['YYYY-MM-DDQ', '2024-07-10Q'],
    ['YYYY-MM-DDY', '2024-07-10Y'],
    ['YYYY-MM-DDL', '2024-07-10L'],
    ['YYYY-MM-DDX', '2024-07-10X'],
    ['YYYY-MM-DDT', '2024-07-10T'],
  ];
  const wb = new lib.Workbook();
  wb.addWorksheet('Dates').addRow([new Date('2024-07-10T00:00:00.000Z')]);
  for (const [dateFormat, output] of expected) {
    assert.equal(
      Buffer.from(await wb.csv.writeBuffer({ dateFormat, dateUTC: true })).toString(),
      output,
      `dateUTC output with ${dateFormat}`,
    );
  }
}

for (const lib of libraries) {
  await read(lib);
  await write(lib);
}
console.log(
  `Checked ${cases.reduce((sum, item) => sum + item.rows.length, 0)} literal token inputs and UTC output with ${libraries.length} libraries in ${process.env.TZ ?? 'local time'}`,
);
