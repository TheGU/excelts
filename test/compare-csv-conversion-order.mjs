#!/usr/bin/env node
// Compare CSV conversion order with ExcelJS 4.4.0.
// Usage: node test/compare-csv-conversion-order.mjs /tmp/excelts-reference [--reference]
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
const libraries = [requireRef('exceljs')];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
const errors = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'];
const labels = ['true', 'false', ...errors];
const row = [...labels, '123', '', '2024-07-12', 'end'];
const plain = [true, false, ...errors.map((error) => ({ error })), 123, null];
const formats = [...labels.map((label) => '[' + label + ']'), '[123]'];
const midnight = new Date(2024, 6, 13);
const matched = [...labels.map(() => midnight), 123, null];
const previous = new Date(2024, 6, 12);
const cases = [
  ['Defaults', undefined, [...plain, previous, 'end']],
  ['Disabled', [], [...plain, '2024-07-12', 'end']],
  ['Literal', formats, [...matched, '2024-07-12', 'end']],
  ['Fallback', ['DD/MM/YYYY', 'YYYY-MM-DD', ...formats], [...matched, previous, 'end']],
  ['Mapped', formats, row],
];

function verify(book) {
  for (const [name, , expected] of cases) {
    const sheet = book.getWorksheet(name);
    for (const [i, value] of expected.entries()) {
      const cell = sheet.getCell(1, i + 1);
      assert.deepEqual(cell.value, value, name + '!' + cell.address);
    }
  }
}

async function exercise(Writer) {
  const book = new Writer.Workbook();
  for (const [sheetName, formats] of cases) {
    const trace = [];
    await book.csv.read(Readable.from([row.join(',')]), {
      sheetName,
      get dateFormats() {
        trace.push('formats');
        return formats;
      },
      get map() {
        trace.push('map');
        return sheetName === 'Mapped' ? (value) => value : undefined;
      },
    });
    assert.deepEqual(trace, ['formats', 'map'], sheetName);
  }
  verify(book);
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) verify(await new Reader.Workbook().xlsx.load(bytes));
}

mock.timers.enable({ apis: ['Date'], now: new Date(2024, 6, 13, 12) });
try {
  for (const Writer of libraries) await exercise(Writer);
} finally {
  mock.timers.reset();
}
console.log(
  `Checked CSV conversion order for ${cases.length * row.length} fields and ${libraries.length ** 2} XLSX transfers in ${process.env.TZ ?? 'local time'}`,
);
