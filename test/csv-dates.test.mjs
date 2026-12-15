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
