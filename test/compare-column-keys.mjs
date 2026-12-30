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
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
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

const reassignmentCases = [
  {
    id: 'column.key reassignment',
    winner: 'original',
    reassign(column) {
      column.key = column.key;
    },
  },
  {
    id: 'column.defn reassignment',
    winner: 'original',
    reassign(column) {
      column.defn = column.defn;
    },
  },
  {
    id: 'setColumnKey order control',
    winner: 'alias',
    reassign(column, sheet) {
      sheet.setColumnKey('code', column);
    },
  },
];

function makeReassignmentBook(Writer, streaming, scenario) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  const sheet = book.addWorksheet('Keys');
  sheet.columns = [{ key: 'code' }, { key: 'other' }];
  const column = sheet.getColumn(1);
  sheet.setColumnKey('alias', column);
  const keys = () => collect(sheet).map(({ key }) => key);
  assert.deepEqual(keys(), ['code', 'other', 'alias']);
  scenario.reassign(column, sheet);
  assert.deepEqual(
    keys(),
    scenario.winner === 'alias' ? ['code', 'other', 'alias'] : ['other', 'alias', 'code'],
    scenario.id,
  );
  sheet.addRow({ code: 'original', alias: 'alias', other: 2 });
  return { book, sheet };
}

function rowValues(sheet) {
  return sheet.getRow(1).values.slice(1, 3);
}

let reassignmentReads = 0;
let reassignmentSecondSaves = 0;
for (const scenario of reassignmentCases) {
  const expected = [scenario.winner, 2];
  for (const streaming of [false, true]) {
    for (const Writer of libraries) {
      const { book, sheet } = makeReassignmentBook(Writer, streaming, scenario);
      assert.deepEqual(rowValues(sheet), expected, `${scenario.id}: live`);
      if (streaming) await book.commit();
      const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
      for (const Reader of libraries) {
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        assert.deepEqual(
          rowValues(loaded.getWorksheet('Keys')),
          expected,
          `${scenario.id}: ${streaming ? 'streaming' : 'document'} ${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} -> ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`,
        );
        reassignmentReads++;
        const second = await loaded.xlsx.writeBuffer();
        for (const Final of libraries) {
          const reloaded = await new Final.Workbook().xlsx.load(second);
          assert.deepEqual(
            rowValues(reloaded.getWorksheet('Keys')),
            expected,
            `${scenario.id}: second save ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'} -> ${Final === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`,
          );
          reassignmentSecondSaves++;
        }
      }
    }
  }
}
console.log(
  `Verified ${passes} column key iteration cases, ${reassignmentCases.length} reassignment cases, ${reassignmentReads} reads and ${reassignmentSecondSaves} second saves`,
);
