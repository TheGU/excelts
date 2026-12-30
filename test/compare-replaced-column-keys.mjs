#!/usr/bin/env node
// Compare column key ownership across columns and model replacement.
// Usage: node test/compare-replaced-column-keys.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const writers = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];
const readers = writers;

function setup(Writer, mode) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Keys');
  sheet.columns = [
    { key: 'previous', width: 11 },
    { key: 'label', width: 22 },
  ];
  const row = sheet.addRow({ previous: 'old A', label: 'old B' });
  const retainedCell = row.getCell(2);
  const retainedColumn = sheet.getColumn(2);
  const otherBook = new Writer.Workbook();
  const replacement = otherBook.addWorksheet('Keys');
  replacement.columns = [
    { key: 'label', width: 33 },
    { key: 'later', width: 44 },
  ];
  replacement.addRow({ label: 'new A', later: 'new B' });
  if (mode === 'columns') sheet.columns = replacement.columns;
  else sheet.model = replacement.model;
  return { book, sheet, row, retainedCell, retainedColumn };
}

function keys(sheet) {
  const result = [];
  sheet.eachColumnKey((column, key) => result.push([key, column?.number]));
  return result;
}

async function inspect(Writer, mode) {
  const { book, sheet, row, retainedCell, retainedColumn } = setup(Writer, mode);
  const referenceModel = Writer === ExcelJS && mode === 'model';
  assert.notEqual(sheet.getColumn(2), retainedColumn);
  assert.equal(sheet.getColumnKey('label'), referenceModel ? retainedColumn : sheet.getColumn(1));
  assert.equal(row.getCell('label'), row.getCell(referenceModel ? 2 : 1));
  assert.equal(sheet.getRow(1) === row, mode === 'columns');
  const before = {
    previous: sheet.getColumnKey('previous')?.number,
    label: sheet.getColumnKey('label')?.number,
    later: sheet.getColumnKey('later')?.number,
    keys: keys(sheet),
  };
  const retained = [
    row.getCell(2) === retainedCell,
    retainedCell.value,
    retainedColumn.number,
    retainedColumn.key,
  ];
  const added = sheet.addRow({ previous: 'prev', label: 'label', later: 'later' });
  const addedValues = [1, 2, 3].map((n) => added.getCell(n).value ?? null);
  const alias = sheet.getColumn(2);
  sheet.setColumnKey('alias', sheet.getColumn(1));
  sheet.setColumnKey('alias', alias);
  assert.equal(row.getCell('alias'), retainedCell);
  const aliased =
    sheet.getColumnKey('alias') === alias &&
    keys(sheet).some(([key, n]) => key === 'alias' && n === 2);
  const bytes = await book.xlsx.writeBuffer();
  const saved = [];
  for (const [name, Reader] of readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(keys(copy.getWorksheet('Keys')), []);
    saved.push([
      name,
      [1, 2, 3].map((n) => copy.getWorksheet('Keys').getRow(2).getCell(n).value ?? null),
    ]);
  }
  return { before, retained, addedValues, aliased, saved };
}

for (const mode of ['columns', 'model']) {
  for (const [name, Writer] of writers) {
    const actual = await inspect(Writer, mode);
    assert.deepEqual(actual.retained, [true, 'old B', 2, 'label']);
    const oldModel = name === 'ExcelJS' && mode === 'model';
    assert.equal(actual.before.previous, name === 'ExcelJS' ? 1 : undefined);
    assert.equal(actual.before.label, oldModel ? 2 : 1);
    assert.equal(actual.before.later, oldModel ? undefined : 2);
    const addedValues =
      name === 'ExcelTS' || mode === 'columns' ? ['label', 'later', null] : ['prev', 'label', null];
    assert.deepEqual(actual.addedValues, addedValues);
    assert.deepEqual(
      actual.saved,
      readers.map(([readerName]) => [readerName, addedValues]),
    );
    assert.equal(actual.aliased, true);
    if (name === 'ExcelTS') {
      assert.deepEqual(actual.before.keys, [
        ['label', 1],
        ['later', 2],
      ]);
    } else {
      assert.deepEqual(
        actual.before.keys,
        mode === 'model'
          ? [
              ['previous', 1],
              ['label', 2],
            ]
          : [
              ['previous', 1],
              ['label', 1],
              ['later', 2],
            ],
      );
    }
  }
}

// Reassigning the sheet's own model should preserve keyed writes. ExcelJS
// retains the original targets, while ExcelTS rebinds to the restored columns.
for (const [name, Writer] of writers) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Keys');
  sheet.columns = [
    { key: 'first', width: 11 },
    { key: 'later', width: 22 },
  ];
  const old = sheet.getColumn(2);
  sheet.setColumnKey('alias', old);
  sheet.deleteColumnKey('first');
  sheet.setColumnKey('later', sheet.getColumn(1));
  sheet.model = sheet.model;
  assert.deepEqual(keys(sheet), [
    ['later', 1],
    ['alias', 2],
  ]);
  assert.equal(sheet.getColumnKey('alias'), name === 'ExcelJS' ? old : sheet.getColumn(2));
  const row = sheet.addRow({ first: 'ignored', later: 'left', alias: 'right' });
  assert.deepEqual(row.values.slice(1), ['left', 'right']);
  assert.equal(row.getCell('alias').address, 'B1');
  const bytes = await book.xlsx.writeBuffer();
  for (const [, Reader] of readers) {
    const restored = (await new Reader.Workbook().xlsx.load(bytes)).getWorksheet('Keys');
    assert.deepEqual(keys(restored), []);
    assert.deepEqual(restored.getRow(1).values.slice(1), ['left', 'right']);
  }
}
console.log(
  `Verified three column key replacement cases across ${3 * writers.length * readers.length} XLSX transfers`,
);
