// Exercise comparison across the entire draft, including mutable Date values.
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

const sheet = new Workbook().addWorksheet('Grid');
const table = sheet.addTable({
  name: 'Totals',
  ref: 'A1',
  columns: [{ name: 'ID' }, { name: 'Label' }, { name: 'Value' }, { name: 'When' }],
  rows: Array.from({ length: 25000 }, (_, i) => [
    i,
    'Item ' + i,
    i * 2,
    new Date(Date.UTC(2025, 1, 1)),
  ]),
});
const cell = sheet.getCell('C25001');
cell.value = 1234567;
table.commit();
assert.equal(cell.value, 1234567);
table.rows[24999][3].setUTCFullYear(2026);
table.commit();
assert.equal(sheet.getCell('D25001').value.getUTCFullYear(), 2026);
assert.equal(cell.value, 49998);
console.log(process.version, 'verified unchanged and edited commits on 100,000 table cells');
