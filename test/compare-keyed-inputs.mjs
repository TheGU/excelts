// Compare keyed worksheet inputs with ExcelJS 4.4.0.
// Usage: node test/compare-keyed-inputs.mjs /tmp/excelts-reference [--reference]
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
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const name = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');
const date = new Date('2020-01-02T03:04:05.000Z');
const item = (sku, qty, active = true) => ({ sku, qty, active, at: date, ignored: 'drop' });

function create(Library) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Inputs');
  // Deliberately differ from the interface property order.
  sheet.columns = [{ key: 'qty' }, { key: 'sku' }, { key: 'at' }, { key: 'active' }];
  sheet.addRow(item('seed', 1));
  sheet.getRow(1).getCell(1).font = { bold: true };
  sheet.addRow(item('append', 0, false));
  sheet.insertRow(2, item('insert', 2));
  sheet.getRow(2).getCell(1).font = { bold: true };
  sheet.addRows([
    item('batch-a', 3, false),
    { sku: 'optional-absent', qty: 8, at: date, unknown: 'drop' },
    ['array-b', 4, date, true],
  ]);
  sheet.insertRows(3, [item('insert-batch', 5), ['array-c', 6, date, false]], 'i');
  return workbook;
}

function value(value) {
  return value instanceof Date ? { date: value.toISOString() } : (value ?? null);
}
function snapshot(sheet) {
  return Array.from({ length: sheet.rowCount }, (_, index) => {
    const row = sheet.getRow(index + 1);
    return {
      values: [1, 2, 3, 4].map((column) => value(row.getCell(column).value)),
      bold: row.getCell(1).font?.bold ?? null,
    };
  });
}
const expected = snapshot(create(ExcelJS).getWorksheet('Inputs'));
assert.deepEqual(
  expected.map((row) => row.values),
  [
    [1, 'seed', { date: date.toISOString() }, true],
    [2, 'insert', { date: date.toISOString() }, true],
    [5, 'insert-batch', { date: date.toISOString() }, true],
    ['array-c', 6, { date: date.toISOString() }, false],
    [0, 'append', { date: date.toISOString() }, false],
    [3, 'batch-a', { date: date.toISOString() }, false],
    [8, 'optional-absent', { date: date.toISOString() }, null],
    ['array-b', 4, { date: date.toISOString() }, true],
  ],
);
assert.equal(expected[2].bold, true, 'insertRows i inherits the preceding row style');
assert.equal(expected[3].bold, true, 'each inserted row inherits the preceding row style');

let reads = 0;
let secondSaves = 0;
for (const Writer of libraries) {
  const original = create(Writer);
  const label = name(Writer);
  assert.deepEqual(snapshot(original.getWorksheet('Inputs')), expected, `${label} live`);
  const bytes = await original.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      snapshot(loaded.getWorksheet('Inputs')),
      expected,
      `${label} -> ${name(Reader)}`,
    );
    reads++;
    // Continue adding keyed rows to imported records, then save and read again.
    loaded.getWorksheet('Inputs').columns = [
      { key: 'qty' },
      { key: 'sku' },
      { key: 'at' },
      { key: 'active' },
    ];
    loaded.getWorksheet('Inputs').addRow(item('after-import', 7, false));
    const withImported = [
      ...expected,
      {
        values: [7, 'after-import', { date: date.toISOString() }, false],
        bold: null,
      },
    ];
    assert.deepEqual(
      snapshot(loaded.getWorksheet('Inputs')),
      withImported,
      `${label} -> ${name(Reader)} append`,
    );
    const saved = await loaded.xlsx.writeBuffer();
    for (const Final of libraries) {
      const reloaded = await new Final.Workbook().xlsx.load(saved);
      assert.deepEqual(
        snapshot(reloaded.getWorksheet('Inputs')),
        withImported,
        `${label} -> ${name(Reader)} -> ${name(Final)}`,
      );
      secondSaves++;
    }
  }
}
console.log(
  `Verified keyed worksheet inputs, ${reads} document reads and ${secondSaves} second saves.`,
);
