import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const path = 'xl/worksheets/sheet1.xml';
const stamp = { year: 2024, month: 2, day: 29, hour: 0, minute: 30, second: 5 };
const dateGroups = Object.keys(stamp).map((dateTimeGrouping, index) => ({
  dateTimeGrouping,
  ...Object.fromEntries(Object.entries(stamp).slice(0, index + 1)),
}));
const choice = { values: ['TBD'], blank: true, calendarType: 'gregorian', dateGroups };
const leapDay = new Date('2024-02-29T00:30:05Z');

async function fixture(date1904, items, calendar = 'gregorian') {
  const book = new Workbook();
  book.properties.date1904 = date1904;
  const sheet = book.addWorksheet('Calendar');
  sheet.addRows([['Date'], [leapDay], ['TBD'], [new Date('2025-03-01T00:00:00Z')]]);
  sheet.getRow(4).hidden = true;
  sheet.autoFilter = 'A1:A4';
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[path]);
  const groups =
    items ??
    dateGroups
      .map(
        (group) =>
          '<dateGroupItem ' +
          Object.entries(group)
            .map(([k, v]) => k + '="' + v + '"')
            .join(' ') +
          '/>',
      )
      .join('');
  files[path] = strToU8(
    xml.replace(
      '<autoFilter ref="A1:A4"/>',
      '<autoFilter ref="A1:A4"><filterColumn colId="0"><filters blank="true" calendarType="' +
        calendar +
        '"><filter val="TBD"/>' +
        groups +
        '</filters></filterColumn></autoFilter>',
    ),
  );
  return zipSync(files);
}
const selections = (sheet) => sheet.model.autoFilterCriteria.columns[0].filters;

test('six worksheet date group units are calendar fields in either date system', async () => {
  for (const date1904 of [false, true]) {
    const input = await fixture(date1904);
    const book = await new Workbook().xlsx.load(input);
    const restored = new Workbook();
    restored.model = book.model;
    const copy = await new Workbook().xlsx.load(await restored.xlsx.writeBuffer());
    for (const current of [book, restored, copy]) {
      const sheet = current.getWorksheet();
      assert.deepEqual(selections(sheet), choice);
      assert.deepEqual(sheet.getCell('A2').value, leapDay);
      assert.equal(sheet.getRow(4).hidden, true);
    }
    const skipped = await new Workbook().xlsx.load(input, { ignoreNodes: ['autoFilter'] });
    assert.equal(skipped.getWorksheet().model.autoFilterCriteria, undefined);
    assert.equal(skipped.getWorksheet().getRow(4).hidden, true);
  }
});

test('date groups detach on worksheet model transfer and reject invalid replacements', async () => {
  const sheet = (await new Workbook().xlsx.load(await fixture(false))).getWorksheet();
  const model = sheet.model;
  const filters = model.autoFilterCriteria.columns[0].filters;
  filters.dateGroups[0].year = 2020;
  assert.deepEqual(selections(sheet), choice);
  sheet.model = model;
  filters.dateGroups[0].year = 2021;
  assert.equal(selections(sheet).dateGroups[0].year, 2020);
  for (const changes of [
    { calendarType: 'other' },
    { dateGroups: {} },
    { dateGroups: [{ year: 2024, dateTimeGrouping: 'day' }] },
    { dateGroups: [{ year: '2024', dateTimeGrouping: 'year' }] },
  ]) {
    const bad = sheet.model;
    Object.assign(bad.autoFilterCriteria.columns[0].filters, changes);
    assert.throws(() => {
      sheet.model = bad;
    });
    assert.equal(selections(sheet).dateGroups[0].year, 2020);
  }
});

test('table dates follow column edits and stay at the last valid commit', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Staff');
  const table = sheet.addTable({
    name: 'Staff',
    ref: 'A1',
    columns: [{ name: 'Date', filters: structuredClone(choice) }],
    rows: [[leapDay], ['TBD']],
  });
  table.addColumn({ name: 'ID' }, [1, 2], 0);
  table.commit();
  const field = table.getColumn(1);
  const read = async () =>
    (await new Workbook().xlsx.load(await book.xlsx.writeBuffer()))
      .getWorksheet()
      .getTable('Staff')
      .getColumn(1).filters;
  assert.deepEqual(await read(), choice);
  field.filters.dateGroups[1].month = 13;
  assert.throws(() => table.commit());
  assert.deepEqual(await read(), choice);
  field.filters = {
    values: [],
    calendarType: 'hijri',
    dateGroups: [{ year: 1445, month: 1, dateTimeGrouping: 'month' }],
  };
  table.commit();
  assert.deepEqual(await read(), field.filters);
});

test('malformed filter date groups drop their column and keep the filter range', async () => {
  const skipped = async (...input) => {
    const sheet = (await new Workbook().xlsx.load(await fixture(false, ...input))).getWorksheet();
    assert.equal(sheet.autoFilter, 'A1:A4');
    assert.equal(sheet.getRow(4).hidden, true);
    assert.deepEqual(sheet.model.autoFilterCriteria.columns, [], input.join());
  };
  for (const attrs of [
    'year="2024"',
    'dateTimeGrouping="year"',
    'dateTimeGrouping="week" year="2024"',
    'dateTimeGrouping="day" year="2024" day="20"',
    ...Object.entries({
      year: '65536',
      month: '0',
      day: '32',
      hour: '24',
      minute: '60',
      second: '-1',
    }).map(
      ([key, bad]) =>
        'dateTimeGrouping="second" ' +
        Object.entries({ ...stamp, [key]: bad })
          .map(([k, v]) => k + '="' + v + '"')
          .join(' '),
    ),
    'dateTimeGrouping="year" year="2e3"',
    'dateTimeGrouping="year" year="2024" xmlns="urn:other"',
  ]) {
    await skipped('<dateGroupItem ' + attrs + '/>');
  }
  await skipped('', 'invalid');
});
