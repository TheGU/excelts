import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import assert from 'node:assert/strict';
import { parseCsvDate, formatCsvDate } from '../lib/csv/dates.js';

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

test('partial CSV dates fill omitted leading components from the local calendar', (t) => {
  t.mock.timers.enable({ apis: ['Date'], now: new Date(2024, 6, 13, 17, 45) });
  for (const [text, format, expected] of [
    ['13:14', 'HH:mm', new Date(2024, 6, 13, 13, 14)],
    ['02 day', 'DD [day]', new Date(2024, 6, 2)],
    ['02-29', 'MM-DD', new Date(2024, 1, 29)],
    ['Jun', 'MMM', new Date(2024, 5, 1)],
    ['2021/05', 'YYYY/MM', new Date(2021, 4, 1)],
    ['2021 day 09', 'YYYY [day] DD', new Date(2021, 0, 9)],
    ['08:45 pm +0530', 'hh:mm a ZZ', new Date('2024-07-13T15:15:00Z')],
  ])
    assert.deepEqual(parseCsvDate(text, [format]), expected, format);
});

test('partial dates reject invalid fields without treating zero as an omitted component', (t) => {
  t.mock.timers.enable({ apis: ['Date'], now: new Date(2023, 3, 30, 12) });
  for (const [text, format] of [
    ['31 day', 'DD [day]'],
    ['02-29', 'MM-DD'],
    ['00-01', 'MM-DD'],
    ['01-00', 'MM-DD'],
    ['0000/02', 'YYYY/MM'],
    ['24:00', 'HH:mm'],
  ])
    assert.equal(parseCsvDate(text, [format]), undefined, text);
});

test('local CSV fields retain historical seconds at midnight and UTC stays exact', () => {
  const date = new Date(1900, 0, 2, 0, 0, 0, 123);
  const pattern = 'YYYY-MM-DD[T]HH:mm:ss.SSS';
  assert.equal(formatCsvDate(date, pattern), '1900-01-02T00:00:00.123');
  assert.equal(formatCsvDate(date, pattern + '[Z]', true), date.toISOString());
});

test('CSV preserves original text if an offset moves a date outside the Excel year range', async () => {
  const records = [
    '1900-01-01T01:00:00+01:01',
    '1900-01-01T01:00:00+01:00',
    '9999-12-31T22:59:59-01:00',
    '9999-12-31T22:59:59-01:01',
    'ok',
  ];
  const book = new Workbook();
  const sheet = await book.csv.read(
    (async function* () {
      yield records.join('\n');
    })(),
  );
  const expected = [
    records[0],
    new Date('1900-01-01T00:00:00Z'),
    new Date('9999-12-31T23:59:59Z'),
    records[3],
    'ok',
  ];
  for (const source of [
    sheet,
    (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet(),
  ]) {
    assert.deepEqual(
      records.map((_, i) => source.getCell(i + 1, 1).value),
      expected,
    );
  }
  // Explicit assignment accepts those instants, as ExcelJS does.
  for (const text of [records[0], records[3]]) {
    sheet.getCell('B1').value = new Date(text);
    assert.deepEqual(sheet.getCell('B1').value, new Date(text));
  }
});

test('repeated date fields must describe the same calendar and time', () => {
  for (const [format, text] of [
    ['YYYY-MM-DD YYYY', '2024-07-10 2023'],
    ['YYYY-MM-DD MMMM', '2024-07-10 June'],
    ['YYYY-MM-DD DD', '2024-07-10 11'],
    ['YYYY-MM-DD HH:mm hh:mm A', '2024-07-10 09:30 09:15 AM'],
    ['YYYY-MM-DD HH hh A', '2024-07-10 13 01 AM'],
    ['YYYY-MM-DD hh A a', '2024-07-10 01 AM pm'],
    ['YYYY-MM-DD HH:mm Z ZZ', '2024-07-10 09:00 +05:30 +0545'],
  ])
    assert.equal(parseCsvDate(text, [format]), undefined, text);
  assert.deepEqual(
    parseCsvDate('2024-07-10 June', ['YYYY-MM-DD MMMM', 'YYYY-MM-DD [June]']),
    new Date(2024, 6, 10),
  );
});

test('repeated tokens compare displayed values before converting explicit offsets', () => {
  assert.deepEqual(parseCsvDate('01 1901-01-01', ['YY YYYY-MM-DD']), new Date(1901, 0, 1));
  assert.equal(parseCsvDate('1901-01-01 01', ['YYYY-MM-DD YY']), undefined);
  assert.deepEqual(
    parseCsvDate('2024-07-10 13 01 PM', ['YYYY-MM-DD HH hh A']),
    new Date(2024, 6, 10, 13),
  );
  assert.deepEqual(
    parseCsvDate('2024-07-10 01 13', ['YYYY-MM-DD hh HH']),
    new Date(2024, 6, 10, 13),
  );
  assert.deepEqual(
    parseCsvDate('2024-07-10 July 00:05 +05:45 +0545', ['YYYY-MM-DD MMMM HH:mm Z ZZ']),
    new Date('2024-07-09T18:20:00Z'),
  );
});

test('weekday width and punctuation control whether a following month name is recognized', () => {
  const date = new Date(2024, 6, 10);
  for (const [format, text, accepted] of [
    ['ddd D MMM YYYY', 'Wed 10 Jul 2024', false],
    ['dddd D MMMM YYYY', 'Wednesday 10 July 2024', false],
    ['ddd, D MMM YYYY', 'Wed, 10 Jul 2024', true],
    ['dddd, D MMM YYYY', 'Wednesday, 10 Jul 2024', false],
    ['D dd MMM YYYY', '10 We Jul 2024', false],
    ['D dd, MMM YYYY', '10 We, Jul 2024', true],
    ['dd D MMM YYYY', 'We 10 Jul 2024', true],
    ['dd D [of] MMMM YYYY', 'We 10 of July 2024', false],
    ['ddd YYYY D MMM', 'Wed 2024 10 Jul', true],
    ['D MMM YYYY dddd', '10 Jul 2024 Wednesday', true],
    ['D MMM YYYY dddd', '10 Jul 2024 Thursday', false],
    ['[Wed] D MMM YYYY', 'Wed 10 Jul 2024', true],
    ['dddd YYYY-MM-DD', 'Wednesday 2024-07-10', true],
  ])
    assert.deepEqual(parseCsvDate(text, [format]), accepted ? date : undefined, format);
  assert.deepEqual(parseCsvDate('Wed 10 Jul 2024', ['ddd D MMM YYYY', '[Wed] D MMM YYYY']), date);
});

test('weekday labels are checked against the wall clock before applying a zone or meridiem', () => {
  const clock = ['dddd YYYY-MM-DD h:mm A'];
  assert.equal(parseCsvDate('Wednesday 2024-07-10 1:00 PM', clock), undefined);
  assert.deepEqual(parseCsvDate('Wednesday 2024-07-10 1:00 AM', clock), new Date(2024, 6, 10, 1));
  assert.deepEqual(parseCsvDate('Sunday 2024-07-07 1:00 PM', clock), new Date(2024, 6, 7, 13));
  assert.deepEqual(
    parseCsvDate('Wednesday 2024-07-10 13 PM', ['dddd YYYY-MM-DD HH A']),
    new Date(2024, 6, 10, 13),
  );
  const zone = ['ddd, D MMM YYYY HH:mm ZZ'];
  assert.deepEqual(
    parseCsvDate('Wed, 10 Jul 2024 00:05 +0545', zone),
    new Date('2024-07-09T18:20Z'),
  );
  assert.equal(parseCsvDate('Tue, 10 Jul 2024 00:05 +0545', zone), undefined);
});

test('CSV import distinguishes parser tokens from bracketed literal date text', () => {
  const date = new Date(2024, 6, 10, 15, 24, 17);
  const stamp = '2024-07-10 15:24:17';
  const base = 'YYYY-MM-DD HH:mm:ss';
  for (const token of ['S', 'SS', 'Q', 'Y', 'w', 'ww', 'L', 'LL', 'l', 'LT', 'LTS']) {
    const text = stamp + '.' + token;
    const format = base + '.' + token;
    const literal = base + '.[' + token + ']';
    assert.equal(parseCsvDate(text, [format]), undefined, format);
    assert.deepEqual(parseCsvDate(text, [literal]), date, literal);
    assert.deepEqual(parseCsvDate(text, [format, literal]), date, format);
    assert.equal(formatCsvDate(date, format), text);
  }
  assert.equal(parseCsvDate(stamp + '.12', [base + '.SS']), undefined);
  assert.deepEqual(
    parseCsvDate(stamp + '.123', [base + '.SSS']),
    new Date(2024, 6, 10, 15, 24, 17, 123),
  );
  assert.equal(parseCsvDate(stamp + '.123S', [base + '.SSSS']), undefined);
  assert.equal(parseCsvDate('24Y-07-10', ['YYY-MM-DD']), undefined);
});

test('CSV literal-only formats need a recognized component and empty brackets stay visible', (t) => {
  t.mock.timers.enable({ apis: ['Date'], now: new Date(2024, 6, 13, 17, 45) });
  for (const label of ['T', 'X', 'x', '?', 'µ', 'yyyy']) {
    assert.equal(parseCsvDate(label, [label]), undefined, label);
    assert.deepEqual(parseCsvDate('2024' + label, ['YYYY' + label]), new Date(2024, 0, 1));
  }
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  for (const [text, format] of [
    ['T', '[T]'],
    ['---', '---'],
    ['X', '[X]'],
    ['z', 'z'],
  ])
    assert.deepEqual(parseCsvDate(text, [format]), today);
  assert.equal(parseCsvDate(formatCsvDate(today, 'ddd'), ['ddd']), undefined);
  assert.deepEqual(parseCsvDate('2024[]', ['YYYY[]']), new Date(2024, 0, 1));
  assert.equal(formatCsvDate(new Date(2024, 0, 1), 'YYYY[]'), '2024[]');
});

test('CSV literal suffixes and real milliseconds survive chunked import and XLSX export', async () => {
  const book = new Workbook();
  const stamp = '2024-07-10 15:24:17';
  await book.csv.read(
    (async function* () {
      yield stamp + '.S';
      yield 'S,' + stamp + '.123,2024 Q,2024 X';
    })(),
    { dateFormats: ['YYYY-MM-DD HH:mm:ss.SS', 'YYYY-MM-DD HH:mm:ss.SSS', 'YYYY Q', 'YYYY [X]'] },
  );
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const item of [book, copy])
    assert.deepEqual(item.getWorksheet().getRow(1).values.slice(1), [
      stamp + '.SS',
      new Date(2024, 6, 10, 15, 24, 17, 123),
      '2024 Q',
      new Date(2024, 0, 1),
    ]);
});
