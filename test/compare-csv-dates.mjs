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
const boundaryCases = [
  ['YYYY-MM-DD', '1900-01-01'],
  ['YYYY-MM-DD', '1900-01-02'],
  ['YYYY-MM-DD HH:mm:ss', '9999-12-31 23:59:59'],
  ['YYYY-MM-DD', '1900-01-03'],
  ['YYYY-MM-DD HH:mm:ss', '9999-12-30 23:59:59'],
];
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
  ...boundaryCases,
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
  for (const dateUTC of [false, true]) {
    const wb = new lib.Workbook();
    wb.addWorksheet('Dates').addRow([new Date(1900, 0, 2), new Date(1900, 0, 2, 0, 0, 0, 123)]);
    for (const dateFormat of [undefined, 'YYYY-MM-DD HH:mm:ss.SSS Z ZZ']) {
      const key = `historical ${dateUTC ? 'UTC' : 'local'} ${dateFormat ?? 'default'}`;
      results[key] = Buffer.from(await wb.csv.writeBuffer({ dateFormat, dateUTC })).toString();
    }
  }
  return results;
}

const zone = process.env.TZ ?? '(system default)';
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
for (const year of [2024, 2023]) {
  mock.timers.enable({ apis: ['Date'], now: new Date(year, 6, 13, 12) });
  try {
    const reference = { read: await read(ExcelJS), write: await write(ExcelJS) };
    const fields = new Map(reference.read.map((field) => [field.raw, field]));
    assert.equal(fields.get('13:14').value, new Date(year, 6, 13, 13, 14).toISOString());
    assert.equal(fields.get('02-29').kind, year === 2024 ? 'date' : 'string');
    assert.equal(fields.get('13-40').kind, 'string');
    assert.equal(fields.get('09').value, 9);
    for (const [, raw] of boundaryCases) {
      assert.equal(fields.get(raw)?.kind, 'date', `ExcelJS should import ${raw} as a date`);
    }
    if (zone === 'Asia/Kathmandu')
      assert.equal(
        reference.write['historical local default'],
        '1900-01-02T00:00:00+05:45,1900-01-02T00:00:00+05:45',
      );
    if (referenceOnly) {
      console.log(`TZ=${zone} July 13, ${year} ExcelJS 4.4.0 observations`);
      console.log(JSON.stringify(reference, null, 2));
    } else {
      const actual = { read: await read(ExcelTS), write: await write(ExcelTS) };
      // ExcelTS preserves text when conversion crosses the supported UTC calendar.
      const expected = {
        ...reference,
        read: reference.read.map((field) => {
          if (field.kind !== 'date') return field;
          const year = new Date(field.value).getUTCFullYear();
          return year < 1900 || year > 9999
            ? { raw: field.raw, kind: 'string', value: field.raw }
            : field;
        }),
      };
      assert.deepEqual(actual, expected, `CSV date behavior differs in ${year} with TZ=${zone}`);
    }
  } finally {
    mock.timers.reset();
  }
}
if (!referenceOnly)
  console.log(
    `Verified CSV dates and supported year limits in leap and non-leap years with TZ=${zone}`,
  );
