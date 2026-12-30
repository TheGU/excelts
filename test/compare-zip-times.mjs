#!/usr/bin/env node
// Compare streaming ZIP timestamp behavior with ExcelJS 4.4.0.
// Usage: node test/compare-zip-times.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { mock } from 'node:test';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libs = [['ExcelJS', ExcelJS], ...(!referenceOnly ? [['ExcelTS', ExcelTS]] : [])];
const stamps = [
  '2024-03-10T02:30:05.000Z',
  '2024-07-13T12:34:57.000Z',
  '1979-12-31T23:59:59.000Z',
  '2044-01-01T00:00:01.000Z',
];
const options = [undefined, false, true];

async function output(lib, forceLocalTime) {
  const zip = {};
  if (forceLocalTime !== undefined) zip.forceLocalTime = forceLocalTime;
  const writer = new lib.stream.xlsx.WorkbookWriter({ zip });
  for (const name of ['A', 'Longer sheet name']) {
    const sheet = writer.addWorksheet(name);
    sheet.addRow([name, 42]).commit();
    sheet.commit();
  }
  await writer.commit();
  return writer.stream.read();
}

function entryTimes(bytes) {
  const end = bytes.length - 22;
  assert.equal(bytes.readUInt32LE(end), 0x06054b50);
  let offset = bytes.readUInt32LE(end + 16);
  const timestamps = new Set();
  let count = 0;
  while (offset < end) {
    assert.equal(bytes.readUInt32LE(offset), 0x02014b50);
    const time = bytes.readUInt16LE(offset + 12);
    const date = bytes.readUInt16LE(offset + 14);
    const nameLength = bytes.readUInt16LE(offset + 28);
    const extraLength = bytes.readUInt16LE(offset + 30);
    const commentLength = bytes.readUInt16LE(offset + 32);
    const name = bytes.toString('utf8', offset + 46, offset + 46 + nameLength);
    const local = bytes.readUInt32LE(offset + 42);
    assert.equal(bytes.readUInt32LE(local), 0x04034b50, name);
    assert.equal(bytes.readUInt16LE(local + 10), time, `${name} local time`);
    assert.equal(bytes.readUInt16LE(local + 12), date, `${name} local date`);
    timestamps.add(`${date}:${time}`);
    count++;
    offset += 46 + nameLength + extraLength + commentLength;
  }
  assert.equal(offset, end);
  assert.ok(count > 1);
  assert.equal(count, bytes.readUInt16LE(end + 10));
  return timestamps;
}

function expected(stamp, local) {
  const date = new Date(stamp);
  let year = local ? date.getFullYear() : date.getUTCFullYear();
  let month = local ? date.getMonth() + 1 : date.getUTCMonth() + 1;
  let day = local ? date.getDate() : date.getUTCDate();
  let hour = local ? date.getHours() : date.getUTCHours();
  let minute = local ? date.getMinutes() : date.getUTCMinutes();
  let second = local ? date.getSeconds() : date.getUTCSeconds();
  if (year < 1980) [year, month, day, hour, minute, second] = [1980, 1, 1, 0, 0, 0];
  if (year > 2043) [year, month, day, hour, minute, second] = [2043, 12, 31, 23, 59, 58];
  return `${((year - 1980) << 9) | (month << 5) | day}:${(hour << 11) | (minute << 5) | Math.floor(second / 2)}`;
}

for (const stamp of stamps) {
  mock.timers.enable({ apis: ['Date'], now: new Date(stamp) });
  try {
    for (const forceLocalTime of options) {
      const times = new Set([expected(stamp, forceLocalTime === true)]);
      for (const [name, lib] of libs) {
        const bytes = await output(lib, forceLocalTime);
        assert.deepEqual(entryTimes(bytes), times, `${name} ${stamp} local=${forceLocalTime}`);
        if (stamp === stamps[1] && forceLocalTime) {
          for (const [readerName, readerLib] of libs) {
            const wb = await new readerLib.Workbook().xlsx.load(bytes);
            assert.equal(wb.getWorksheet('A').getCell('A1').value, 'A', `${name} to ${readerName}`);
            assert.equal(wb.getWorksheet('Longer sheet name').getCell('B1').value, 42);
          }
        }
      }
    }
  } finally {
    mock.timers.reset();
  }
}

console.log(
  `Verified streaming ZIP timestamps and reader transfers with TZ=${process.env.TZ ?? '(system default)'}`,
);
