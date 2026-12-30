#!/usr/bin/env node
// Compare column key and handle shifts with ExcelJS 4.4.0.
// Usage: node test/compare-column-shifts.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];
const cases = [
  {
    removed: 0,
    inserted: 1,
    keys: [
      ['first', 1],
      ['second', 3],
      ['third', 4],
      ['alias', 2],
      ['tailAlias', 3],
    ],
    hiddenB: true,
  },
  {
    removed: 1,
    inserted: 0,
    keys: [
      ['first', 1],
      ['third', 2],
      ['alias', 2],
      ['tailAlias', 3],
    ],
    hiddenB: false,
  },
  {
    removed: 1,
    inserted: 2,
    keys: [
      ['first', 1],
      ['second', 2],
      ['third', 4],
      ['alias', 2],
      ['tailAlias', 3],
    ],
    hiddenB: true,
  },
  {
    removed: 2,
    inserted: 1,
    keys: [
      ['first', 1],
      ['second', 2],
      ['alias', 2],
      ['tailAlias', 3],
    ],
    hiddenB: true,
  },
];

function bindings(sheet) {
  const result = [];
  sheet.eachColumnKey((column, key) => result.push([key, column?.number]));
  return result;
}

function setup(Writer) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Shifts');
  sheet.columns = [
    { key: 'first', width: 12 },
    { key: 'second', width: 13, hidden: true },
    { key: 'third', width: 14 },
  ];
  const handles = [1, 2, 3].map((number) => sheet.getColumn(number));
  sheet.setColumnKey('alias', handles[1]);
  sheet.setColumnKey('tailAlias', handles[2]);
  sheet.addRow(['seed-A', 'seed-B', 'seed-C']);
  return { book, sheet, handles };
}

async function write([writerName, Writer], { removed, inserted, keys, hiddenB }) {
  const { book, sheet, handles } = setup(Writer);
  sheet.spliceColumns(2, removed, ...Array.from({ length: inserted }, (_, i) => [`new-${i + 1}`]));
  assert.equal(sheet.getColumn(2), handles[1], `${writerName}: B handle stays at B`);
  assert.equal(sheet.getColumn(3), handles[2], `${writerName}: C handle stays at C`);
  assert.equal(sheet.getColumn(2).hidden, hiddenB, `${writerName}: B visibility`);
  assert.equal(sheet.getColumnKey('alias'), handles[1]);
  assert.equal(sheet.getColumnKey('tailAlias'), handles[2]);
  const seen = bindings(sheet);
  assert.deepEqual(seen, keys);

  const record = { first: 'key-first', second: 'key-second', third: 'key-third' };
  const aliases = { alias: 'alias-value', tailAlias: 'tail-value' };
  sheet.addRow(record);
  sheet.addRow(aliases);
  sheet.addRow({ ...record, ...aliases });
  const rows = [record, aliases, { ...record, ...aliases }].map((input) => {
    const values = [null, null, null, null];
    for (const [key, n] of keys) if (Object.hasOwn(input, key)) values[n - 1] = input[key];
    return values;
  });
  checkRows(sheet, rows, hiddenB, writerName);
  return { writerName, bytes: await book.xlsx.writeBuffer(), rows };
}

function checkRows(sheet, rows, hiddenB, label) {
  assert.equal(sheet.getColumn(2).hidden, hiddenB, label);
  for (const [i, expected] of rows.entries()) {
    const actual = expected.map((_, j) => sheet.findCell(i + 2, j + 1)?.value ?? null);
    assert.deepEqual(actual, expected, label);
  }
}

function checkKeyWalk(Writer) {
  const sheet = new Writer.Workbook().addWorksheet('Walk');
  sheet.columns = [{ key: 'first' }, { key: 'second' }, { key: 'third' }];
  sheet.eachColumnKey((column, key) => {
    if (key !== 'first') return;
    sheet.deleteColumnKey('second');
    sheet.setColumnKey('second', sheet.getColumn(1));
    sheet.deleteColumnKey('third');
    sheet.setColumnKey('new', sheet.getColumn(3));
  });
  sheet.spliceColumns(1, 1);
  assert.deepEqual(bindings(sheet), [
    ['second', 1],
    ['new', 3],
    ['third', 2],
  ]);
}

let transfers = 0;
for (const testCase of cases) {
  for (const writer of libraries) {
    const { writerName, bytes, rows } = await write(writer, testCase);
    for (const [readerName, Reader] of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const label = writerName + ' to ' + readerName;
      checkRows(copy.getWorksheet('Shifts'), rows, testCase.hiddenB, label);
      const saved = await copy.xlsx.writeBuffer();
      for (const [nextName, Next] of libraries) {
        const reload = await new Next.Workbook().xlsx.load(saved);
        checkRows(reload.getWorksheet('Shifts'), rows, testCase.hiddenB, label + ' to ' + nextName);
      }
      transfers++;
    }
  }
}
for (const [, Writer] of libraries) checkKeyWalk(Writer);
console.log(
  `Verified ${cases.length} column shifts across ${transfers} writer/reader transfers and ${transfers * libraries.length} second reads`,
);
