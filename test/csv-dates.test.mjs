import test from 'node:test';
import assert from 'node:assert/strict';
import { parseCsvDate, formatCsvDate } from '../dist/csv/dates.js';

test('CSV dates parse strict supported formats and reject impossible dates', () => {
  assert.equal(
    parseCsvDate('2024-07-03T01:02:03+00:00')?.toISOString(),
    '2024-07-03T01:02:03.000Z',
  );
  assert.equal(parseCsvDate('07-03-2024')?.getTime(), new Date(2024, 6, 3).getTime());
  assert.equal(parseCsvDate('2024-02-30'), undefined);
});

test('CSV date formatting supports custom tokens and UTC', () => {
  assert.equal(
    formatCsvDate(new Date('2024-07-03T01:02:03.456Z'), 'YYYY-MM-DD[T]HH:mm:ss.SSS Z', true),
    '2024-07-03T01:02:03.456 +00:00',
  );
});

test('English names, clock widths, and escaped words round trip in custom CSV dates', () => {
  const date = new Date(2024, 1, 29, 0, 3, 4, 123);
  const format = 'D MMMM YYYY [at] h:m:s.SSS A d dd ddd dddd';
  const value = '29 February 2024 at 12:3:4.123 AM 4 Th Thu Thursday';
  assert.equal(formatCsvDate(date, format), value);
  assert.deepEqual(parseCsvDate(value, [format]), date);
  assert.equal(parseCsvDate(value.replace('Thursday', 'Friday'), [format]), undefined);
  assert.equal(formatCsvDate(date, 'YY-M-D H:m:s hh a [YYYY]'), '24-2-29 0:3:4 12 am YYYY');
  assert.equal(formatCsvDate(date, 'DD MMM YYYY h:mm A'), '29 Feb 2024 12:03 AM');
});

test('short years pivot after 68 and twelve-hour parsing distinguishes midnight and noon', () => {
  const fmt = ['M/D/YY h:mm a'];
  for (const [text, year, hour] of [
    ['1/2/69 12:30 am', 1969, 0],
    ['1/2/68 12:30 pm', 2068, 12],
    ['1/2/24 7:30 pm', 2024, 19],
  ]) {
    assert.deepEqual(parseCsvDate(text, fmt), new Date(year, 0, 2, hour, 30));
  }
  for (const bad of [
    '01/2/24 1:30 pm',
    '1/2/24 0:30 pm',
    '1/2/24 13:30 am',
    '1/2/24 1:30 PM',
    '1/2/24 1:60 am',
    '2/29/23 1:30 pm',
  ])
    assert.equal(parseCsvDate(bad, fmt), undefined, bad);
  assert.equal(parseCsvDate('29 Feb 2023', ['DD MMM YYYY']), undefined);
  assert.equal(parseCsvDate('29 February 2024', ['DD MMM YYYY']), undefined);
});

test('compact offsets preserve the represented instant independently of the local zone', () => {
  const date = new Date('2024-07-03T00:01:02Z');
  const format = 'YYYY-MM-DD HH:mm:ss ZZ';
  assert.equal(formatCsvDate(date, format, true), '2024-07-03 00:01:02 +0000');
  assert.deepEqual(parseCsvDate('2024-07-03 05:31:02 +0530', [format]), date);
  assert.deepEqual(parseCsvDate('2024-07-02 20:01:02 -0400', [format]), date);
  assert.equal(parseCsvDate('2024-07-03 00:01:02 +1260', [format]), undefined);
});
