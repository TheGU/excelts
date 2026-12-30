#!/usr/bin/env node
// Compare weekday placement in CSV dates with ExcelJS 4.4.0.
// Usage: node test/compare-csv-weekdays.mjs /tmp/excelts-reference [--reference]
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

const days = [
  ['Sun', 'Sunday', 7],
  ['Mon', 'Monday', 8],
  ['Tue', 'Tuesday', 9],
  ['Wed', 'Wednesday', 10],
  ['Thu', 'Thursday', 11],
  ['Fri', 'Friday', 12],
  ['Sat', 'Saturday', 13],
];
const groups = [];
for (const [token, index] of [
  ['ddd', 0],
  ['dddd', 1],
]) {
  for (const [monthToken, month] of [
    ['MMM', 'Jul'],
    ['MMMM', 'July'],
  ]) {
    for (const [pattern, recognized] of [
      ['W D M YYYY', false],
      ['W, D M YYYY', token === 'ddd'],
      ['D W M YYYY', false],
      ['D M W YYYY', true],
      ['D M YYYY W', true],
    ]) {
      const format = pattern.replace('W', token).replace('M', monthToken);
      const rows = days.map((day) => {
        const input = pattern
          .replace('D', day[2])
          .replace('M', month)
          .replace('W', day[index])
          .replace('YYYY', '2024');
        return [input, recognized ? new Date(2024, 6, day[2]) : input];
      });
      groups.push({ format, rows });
    }
  }
}
groups.push(
  {
    format: 'dddd YYYY-MM-DD h:mm A',
    rows: days.flatMap(([, full, day]) => {
      const prefix = `${full} 2024-07-${String(day).padStart(2, '0')} 1:00`;
      return [
        [prefix + ' AM', new Date(2024, 6, day, 1)],
        [prefix + ' PM', full.length <= 6 ? new Date(2024, 6, day, 13) : prefix + ' PM'],
      ];
    }),
  },
  {
    format: 'YYYY-MM-DD ddd',
    rows: [
      ['2024-07-10 Wed', new Date(2024, 6, 10)],
      ['2024-07-10 Thu', '2024-07-10 Thu'],
    ],
  },
  { format: 'D MMMM YYYY dddd', rows: [['10 July 2024 Thursday', '10 July 2024 Thursday']] },
  {
    format: ['ddd D MMM YYYY', '[Wed] D MMM YYYY'],
    rows: [
      ['Wed 10 Jul 2024', new Date(2024, 6, 10)],
      ['Tue 9 Jul 2024', 'Tue 9 Jul 2024'],
    ],
  },
);

for (const lib of libraries) {
  for (const { format, rows } of groups) {
    const csv = rows.map(([input]) => `"${input}"`).join('\n');
    const sheet = await new lib.Workbook().csv.read(Readable.from([csv]), {
      dateFormats: Array.isArray(format) ? format : [format],
    });
    rows.forEach(([input, expected], index) =>
      assert.deepEqual(sheet.getCell(index + 1, 1).value, expected, `${format} with ${input}`),
    );
  }
}
console.log(
  `Checked ${groups.reduce((count, group) => count + group.rows.length, 0)} weekday date values with ${libraries.length} libraries in ${process.env.TZ ?? 'local time'}`,
);
