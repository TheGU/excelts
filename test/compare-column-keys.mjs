#!/usr/bin/env node
// Compare column key iteration with ExcelJS 4.4.0.
// Usage: node test/compare-column-keys.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function worksheet(Writer, streaming) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  const sheet = book.addWorksheet('Keys');
  for (const [key, number] of [
    ['zz', 1],
    ['10', 2],
    ['2', 3],
    ['alpha', 4],
  ]) {
    const column = sheet.getColumn(number);
    column.key = key;
  }
  return { book, sheet };
}

function collect(sheet) {
  const seen = [];
  sheet.eachColumnKey(function (column, key) {
    seen.push({ args: arguments.length, key, number: column?.number });
  });
  return seen;
}

const expectedInitial = [
  { args: 2, key: '2', number: 3 },
  { args: 2, key: '10', number: 2 },
  { args: 2, key: 'zz', number: 1 },
  { args: 2, key: 'alpha', number: 4 },
];

let passes = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const { book, sheet } = worksheet(Writer, streaming);
    assert.deepEqual(
      collect(sheet),
      expectedInitial,
      'integer keys sort before insertion ordered names',
    );

    const changed = [];
    sheet.eachColumnKey(function (column, key) {
      changed.push({ args: arguments.length, key, number: column?.number });
      if (key === 'zz') {
        sheet.deleteColumnKey('alpha');
        sheet.setColumnKey('alpha', sheet.getColumn(7));
        sheet.setColumnKey('extra', sheet.getColumn(8));
      }
    });
    assert.deepEqual(
      changed,
      [
        { args: 2, key: '2', number: 3 },
        { args: 2, key: '10', number: 2 },
        { args: 2, key: 'zz', number: 1 },
        { args: 2, key: 'alpha', number: 7 },
      ],
      'iteration keys are fixed while values are looked up at visit time',
    );
    assert.deepEqual(
      collect(sheet).map(({ key, number }) => [key, number]),
      [
        ['2', 3],
        ['10', 2],
        ['zz', 1],
        ['alpha', 7],
        ['extra', 8],
      ],
      'new keys appear on the next pass',
    );

    const removed = [];
    sheet.deleteColumnKey('alpha');
    sheet.setColumnKey('alpha', sheet.getColumn(4));
    sheet.eachColumnKey((column, key) => {
      removed.push([key, column?.number]);
      if (key === 'zz') sheet.deleteColumnKey('alpha');
    });
    assert.deepEqual(removed, [
      ['2', 3],
      ['10', 2],
      ['zz', 1],
      ['extra', 8],
      ['alpha', undefined],
    ]);

    const nested = [];
    sheet.setColumnKey('alpha', sheet.getColumn(4));
    sheet.eachColumnKey((column, key) => {
      if (key !== 'zz') return;
      sheet.eachColumnKey((inner, innerKey) => nested.push([innerKey, inner?.number]));
    });
    assert.deepEqual(nested, [
      ['2', 3],
      ['10', 2],
      ['zz', 1],
      ['extra', 8],
      ['alpha', 4],
    ]);
    sheet.setColumnKey('02', sheet.getColumn(1));
    sheet.setColumnKey('2.0', sheet.getColumn(1));
    sheet.setColumnKey('alias', sheet.getColumn(1));
    sheet.setColumnKey('alias', sheet.getColumn(2));
    assert.deepEqual(
      collect(sheet)
        .slice(-3)
        .map(({ key, number }) => [key, number]),
      [
        ['02', 1],
        ['2.0', 1],
        ['alias', 2],
      ],
    );
    const input = book.addWorksheet('Input');
    input.columns = [{ key: 'label' }, { key: 'next' }];
    input.setColumnKey('2', input.getColumn(1));
    const record = {
      2: 'earlier',
      get label() {
        input.setColumnKey('extra', input.getColumn(2));
        return 'name';
      },
      next: 'second',
      extra: 'later',
    };
    assert.deepEqual(input.addRow(record).values.slice(1), ['name', 'second']);
    assert.deepEqual(input.addRow(record).values.slice(1), ['name', 'later']);
    passes++;
    if (streaming) await book.commit();
  }
}
console.log(`Verified ${passes} column key iteration cases`);
