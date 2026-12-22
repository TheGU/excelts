#!/usr/bin/env node
// Compare CSV date parsing and formatting with ExcelJS 4.4.0.
// Usage: node test/compare-csv-dates.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { mock } from 'node:test';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');

const stamp = '2024-01-02T00:05:06.000Z';
const readCases = [
  ['YY-M-D H:m:s', '24-1-2 0:5:6'],
  ['DD MMM YYYY h:mm A', '02 Jan 2024 12:05 AM'],
  ['D MMMM YYYY hh:mm:ss a', '2 January 2024 12:05:06 am'],
  ['YYYY-MM-DD HH:mm:ss[Z]', '2024-01-02 00:05:06Z'],
  ['YYYY-MM-DD HH:mm:ss d dd ddd dddd', '2024-01-02 00:05:06 2 Tu Tue Tuesday'],
  ['M/D/YY h:mm a', '1/2/68 12:30 pm'],
  ['M/D/YY h:mm a', '1/2/69 7:30 pm'],
  ['YYYY-MM-DD HH:mm:ss', '2024-03-10 02:30:00'],
  ['YYYY-MM-DD HH:mm:ss', '2024-02-30 00:00:00'],
  ['HH:mm', '13:14'],
  ['MM-DD', '02-29'],
  ['MMMM', 'July'],
  ['D [day]', '5 day'],
  ['YYYY-MM', '2023-04'],
  ['YYYY-MM-DD', '2023-02-29'],
  ['MM-DD', '13-40'],
  ['DD', '09'],
];
const writeCases = [
  ['YY-M-D H:m:s', false],
  ['DD MMM YYYY h:mm A', false],
  ['D MMMM YYYY hh:mm:ss a', false],
  ['YYYY-MM-DD HH:mm:ss d dd ddd dddd', true],
  ['YYYY-MM-DD HH:mm:ss Z ZZ', true],
  ['YYYY-MM-DD HH:mm:ss Z ZZ', false],
  ['D MMMM YYYY hh:mm:ss a', true],
];

async function read(lib) {
  const wb = new lib.Workbook();
  const csv = readCases.map(([, text]) => text).join('\n');
  const sheet = await wb.csv.read(Readable.from([csv]), {
    dateFormats: readCases.map(([format]) => format),
  });
  return readCases.map(([, raw], i) => {
    const value = sheet.getCell(i + 1, 1).value;
    return {
      raw,
      kind: value instanceof Date ? 'date' : typeof value,
      value: value instanceof Date ? value.toISOString() : value,
    };
  });
}

async function write(lib) {
  const results = {};
  for (const [format, utc] of writeCases) {
    const wb = new lib.Workbook();
    wb.addWorksheet('Dates').addRow([new Date(stamp), new Date('2024-07-02T12:35:46Z')]);
    results[`${format} / ${utc ? 'UTC' : 'local'}`] = Buffer.from(
      await wb.csv.writeBuffer({ dateFormat: format, dateUTC: utc }),
    ).toString();
  }
  return results;
}

const zone = process.env.TZ ?? '(system default)';
const ExcelTS = referenceOnly ? undefined : await import('excelts');
for (const year of [2024, 2023]) {
  mock.timers.enable({ apis: ['Date'], now: new Date(year, 6, 13, 12) });
  try {
    const reference = { read: await read(ExcelJS), write: await write(ExcelJS) };
    const fields = new Map(reference.read.map((field) => [field.raw, field]));
    assert.equal(fields.get('13:14').value, new Date(year, 6, 13, 13, 14).toISOString());
    assert.equal(fields.get('02-29').kind, year === 2024 ? 'date' : 'string');
    assert.equal(fields.get('13-40').kind, 'string');
    assert.equal(fields.get('09').value, 9);
    if (referenceOnly) {
      console.log(`TZ=${zone} July 13, ${year} ExcelJS 4.4.0 observations`);
      console.log(JSON.stringify(reference, null, 2));
    } else {
      const actual = { read: await read(ExcelTS), write: await write(ExcelTS) };
      assert.deepEqual(actual, reference, `CSV date behavior differs in ${year} with TZ=${zone}`);
    }
  } finally {
    mock.timers.reset();
  }
}
if (!referenceOnly)
  console.log(`CSV dates match ExcelJS in leap and non-leap years with TZ=${zone}`);
