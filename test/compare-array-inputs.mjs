// Compare worksheet and table array inputs with ExcelJS 4.4.0.
// Usage: node test/compare-array-inputs.mjs /tmp/excelts-reference [--reference]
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

const cases = [
  {
    id: 'worksheet append and insert arrays',
    apply(sheet) {
      sheet.columns = [{ key: 'first' }, { key: 'second' }, { key: 'third' }];
      const values = [undefined, 'key', false, 0, date];
      sheet.addRow(values);
      sheet.insertRow(2, values);
      sheet.addRows([
        ['sparse', , false],
        [],
        ['tail', 0],
        { first: 'by key', second: false, third: 0 },
      ]);
      sheet.insertRows(2, [
        ['inserted', , date],
        ['second', false],
      ]);
    },
  },
  {
    id: 'table creation and row and column arrays',
    apply(sheet) {
      const rows = [['one', false, 0, date], ['two', , false], ['three']];
      const table = sheet.addTable({
        name: 'Items',
        ref: 'A1',
        columns: [{ name: 'Key' }, { name: 'Flag' }, { name: 'Count' }, { name: 'When' }],
        rows,
      });
      table.addRow(['four', false, 0, date]);
      table.addColumn({ name: 'Extra' }, ['x', , false, 0], 1);
      table.commit();
    },
  },
];

function normalize(value) {
  if (value instanceof Date) return { date: value.toISOString() };
  return value ?? null;
}
function snapshot(sheet) {
  const cells = Array.from({ length: 8 }, (_, r) =>
    Array.from({ length: 8 }, (_, c) => normalize(sheet.findRow(r + 1)?.findCell(c + 1)?.value)),
  );
  const table = sheet.getTable('Items');
  return {
    cells,
    table: table
      ? { ref: table.model.tableRef, columns: table.model.columns.map((column) => column.name) }
      : null,
  };
}
function create(Library, scenario) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Inputs');
  scenario.apply(sheet);
  return workbook;
}

let reads = 0;
let secondSaves = 0;
for (const scenario of cases) {
  const reference = create(ExcelJS, scenario);
  const expected = snapshot(reference.getWorksheet('Inputs'));
  if (!expected.table) assert.deepEqual(expected.cells[7].slice(0, 3), ['by key', false, 0]);
  else assert.deepEqual(expected.cells[4].slice(0, 4), ['four', 0, false, 0]);
  for (const Writer of libraries) {
    const original = create(Writer, scenario);
    const label = `${scenario.id}: ${name(Writer)}`;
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
      const saved = await loaded.xlsx.writeBuffer();
      for (const Final of libraries) {
        const reloaded = await new Final.Workbook().xlsx.load(saved);
        assert.deepEqual(
          snapshot(reloaded.getWorksheet('Inputs')),
          expected,
          `${label} -> ${name(Reader)} -> ${name(Final)}`,
        );
        secondSaves++;
      }
    }
  }
}
console.log(
  `Verified ${cases.length} dynamic array input cases, ${reads} document reads and ${secondSaves} second saves.`,
);
