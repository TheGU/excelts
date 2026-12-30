// Compare delayed table totals caches and their serialized cell results.
// Usage: node test/compare-table-caches.mjs /tmp/excelts-reference [--reference]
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

const tableModel = () => ({
  name: 'Cache',
  ref: 'A1',
  totalsRow: false,
  columns: [
    { name: 'Label', totalsRowLabel: 'Total' },
    { name: 'Zero', totalsRowResult: 0 },
    { name: 'Value', totalsRowResult: 12 },
  ],
  rows: [['a', 0, 12]],
});

function inspect(sheet, hasCache, active) {
  const table = sheet.getTable('Cache');
  for (const [i, result] of [0, 12].entries()) {
    const column = table.getColumn(i + 1);
    assert.equal(column.totalsRowResult, hasCache ? result : undefined, column.name);
    const cell = sheet.getCell(3, i + 2);
    assert.equal(cell.result, active ? result : undefined, column.name);
    if (active)
      assert.equal(
        cell.formula,
        i === 0 ? 'SUBTOTAL(109,Cache[Zero])' : 'SUBTOTAL(104,Cache[Value])',
      );
  }
}

for (const Writer of libraries) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Data');
  const table = sheet.addTable(tableModel());
  inspect(sheet, true, false);
  table.commit();
  inspect(sheet, true, false);
  table.totalsRow = true;
  for (const active of [true, false, true]) {
    table.getColumn(1).totalsRowFunction = active ? 'sum' : 'none';
    table.getColumn(2).totalsRowFunction = active ? 'max' : 'none';
    table.commit();
    inspect(sheet, true, active);
  }
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const restored = copy.getWorksheet('Data');
    inspect(restored, Reader === ExcelTS, true);
    restored.getTable('Cache').commit();
    inspect(restored, Reader === ExcelTS, true);
    const second = await copy.xlsx.writeBuffer();
    for (const Next of libraries) {
      const saved = await new Next.Workbook().xlsx.load(second);
      inspect(saved.getWorksheet('Data'), Next === ExcelTS, true);
    }
  }
}
console.log(
  `Verified delayed table totals, ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves`,
);
