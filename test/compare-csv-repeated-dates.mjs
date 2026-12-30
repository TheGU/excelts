#!/usr/bin/env node
// Compare repeated CSV date fields with ExcelJS 4.4.0.
// Usage: node test/compare-csv-repeated-dates.mjs /tmp/excelts-reference [--reference]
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

const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
const local = (...time) => new Date(2024, 6, 10, ...time);
// Every pair starts with a matching value. The second stays text unless a
// later format matches or the expected result is supplied explicitly.
const groups = [
  ['YY/YYYY-MM-DD', '24/2024-07-10', '23/2024-07-10', local()],
  ['YYYY-MM-DD YYYY', '2024-07-10 2024', '2024-07-10 2023', local()],
  ['YYYY-MM-DD YY', '2024-07-10 24', '1901-01-01 01', local()],
  ['YYYY-MM-DD MM', '2024-07-10 07', '2024-07-10 06', local()],
  ['YYYY-MM-DD MMMM', '2024-07-10 July', '2024-07-10 June', local()],
  ['YYYY-MM-DD DD', '2024-07-10 10', '2024-07-10 09', local()],
  ['YYYY-MM-DD HH HH', '2024-07-10 13 13', '2024-07-10 13 12', local(13)],
  ['YYYY-MM-DD HH hh A', '2024-07-10 13 01 PM', '2024-07-10 13 01 AM', local(13)],
  ['YYYY-MM-DD hh A a', '2024-07-10 01 PM pm', '2024-07-10 01 AM pm', local(13)],
  ['YYYY-MM-DD HH:mm mm', '2024-07-10 10:20 20', '2024-07-10 10:20 21', local(10, 20)],
  ['YYYY-MM-DD HH:mm:ss ss', '2024-07-10 10:20:30 30', '2024-07-10 10:20:30 29', local(10, 20, 30)],
  [
    'YYYY-MM-DD HH:mm:ss.SSS SSS',
    '2024-07-10 10:20:30.123 123',
    '2024-07-10 10:20:30.123 122',
    local(10, 20, 30, 123),
  ],
  [
    ['YYYY-MM-DD MMMM', 'YYYY-MM-DD [June]'],
    '2024-07-10 July',
    '2024-07-10 June',
    local(),
    local(),
  ],
];

for (const lib of libraries) {
  for (const [format, first, second, date, fallback = second] of groups) {
    const sheet = await new lib.Workbook().csv.read(Readable.from([first, '\n', second]), {
      dateFormats: Array.isArray(format) ? format : [format],
    });
    assert.deepEqual(sheet.getCell('A1').value, date, first);
    assert.deepEqual(sheet.getCell('A2').value, fallback, second);
  }
}
console.log(
  `Checked ${groups.length * 2} repeated date fields with ${libraries.length} libraries in ${process.env.TZ ?? 'local time'}`,
);
