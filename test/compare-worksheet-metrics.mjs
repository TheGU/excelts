// Compare the four documented worksheet counts around sparse edits and reload.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const prefix = process.argv.slice(2).find((arg) => arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push((await import('@thegu/excelts')).default);

function counts(sheet) {
  return [sheet.rowCount, sheet.actualRowCount, sheet.columnCount, sheet.actualColumnCount];
}

for (const writer of libraries) {
  const book = new writer.Workbook();
  const sheet = book.addWorksheet('Metrics');
  assert.deepEqual(counts(sheet), [0, 0, 0, 0]);
  sheet.getCell('B2').value = 'sparse';
  sheet.getCell('G5').value = 0;
  sheet.getRow(8);
  sheet.getCell('D3').value = false;
  sheet.getCell('K4'); // A row with no values contributes no columns.
  assert.deepEqual(counts(sheet), [8, 3, 7, 3], 'sparse values and empty rows');
  sheet.getCell('G5').value = null;
  assert.deepEqual(counts(sheet), [8, 2, 4, 2], 'cleared last value');
  sheet.mergeCells('C10:E10');
  assert.deepEqual(counts(sheet), [10, 3, 5, 3], 'blank master with two merged followers');
  sheet.getCell('L3'); // In a populated row, an allocated blank contributes to its width.
  assert.deepEqual(counts(sheet), [10, 3, 12, 3], 'blank on a populated row');
  const bytes = await book.xlsx.writeBuffer();
  for (const reader of libraries) {
    const copy = await new reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      counts(copy.getWorksheet('Metrics')),
      [10, 3, 5, 3],
      'unformatted blank omitted on save',
    );
  }
}

console.log(`Checked four worksheet counts across ${libraries.length ** 2} document transfers`);
