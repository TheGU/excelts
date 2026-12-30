// Exercise comparison across the entire draft, including mutable Date values.
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

const sheet = new Workbook().addWorksheet('Grid');
let reads = 0;
const font = {
  get bold() {
    reads++;
    return true;
  },
  color: { argb: 'FF123456' },
};
const table = sheet.addTable({
  name: 'Totals',
  ref: 'A1',
  columns: [
    { name: 'ID' },
    { name: 'Label' },
    { name: 'Value', style: { font } },
    { name: 'When' },
  ],
  rows: Array.from({ length: 25000 }, (_, i) => [
    i,
    'Item ' + i,
    i * 2,
    new Date(Date.UTC(2025, 1, 1)),
  ]),
});
const cell = sheet.getCell('C25001');
assert.equal(reads, 1);
assert.equal(cell.font, font);
cell.value = 1234567;
cell.font.color.argb = 'FF000099';
table.commit();
assert.equal(reads, 2);
assert.equal(cell.value, 1234567);
assert.equal(sheet.getCell('C1').font.color.argb, 'FF000099');
table.rows[24999][3].setUTCFullYear(2026);
table.commit();
assert.equal(sheet.getCell('D25001').value.getUTCFullYear(), 2026);
assert.equal(cell.value, 49998);
assert.equal(reads, 3);
assert.equal(cell.font, font);
console.log(process.version, 'verified unchanged and edited commits on 100,000 table cells');
