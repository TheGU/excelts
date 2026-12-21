// ExcelJS 4.4.0 README, Handling Individual Cells and Merged Cells.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from 'excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];
const date = new Date(1968, 5, 1);
function checkDate(sheet, lib) {
  const cell = sheet.getCell('C3');
  assert.deepEqual(cell.value, date);
  assert.equal(cell.type, lib.ValueType.Date);
  assert.equal(cell.text, String(date));
  assert.equal('<div>' + cell.html + '</div>', '<div>' + String(date) + '</div>');
}
for (const writer of libraries) {
  const book = new writer.Workbook();
  const sheet = book.addWorksheet('Cells');
  sheet.getCell('C3').value = date;
  checkDate(sheet, writer);
  const a = sheet.getCell('A4'),
    b = sheet.getCell('B5');
  assert.notEqual(a.style, b.style);
  sheet.mergeCells('A4:B5');
  b.value = 'Hello, World!';
  assert.equal(b.value, a.value);
  assert.equal(b.master, a);
  assert.equal(b.style, a.style);
  const shared = b.style;
  const font = { name: 'Arial', size: 12 };
  b.style.font = font;
  assert.equal(a.style.font === font, writer === ExcelJS);
  assert.deepEqual(a.style.font, font);
  assert.equal(b.font, a.font);
  assert.equal(a.style, shared);
  sheet.unMergeCells('A4');
  assert.notEqual(b.style, a.style);
  assert.notEqual(b.style.font, font);
  assert.equal(a.style, shared);
  assert.equal(b.style.font, undefined);
  assert.equal(b.value, null);
  const byCells = book.addWorksheet('By cells');
  byCells.mergeCells('K10', 'M12');
  const byNumbers = book.addWorksheet('By numbers');
  byNumbers.mergeCells(10, 11, 12, 13);
  for (const other of [byCells, byNumbers]) {
    const follower = other.getCell('M12');
    follower.value = 'Group';
    follower.style.font = { bold: true };
    assert.equal(follower.master, other.getCell('K10'));
    assert.equal(follower.master.style.font.bold, true);
  }
  const bytes = await book.xlsx.writeBuffer();
  for (const reader of libraries) {
    const copy = await new reader.Workbook().xlsx.load(bytes);
    const cells = copy.getWorksheet('Cells');
    checkDate(cells, reader);
    const master = cells.getCell('A4');
    assert.equal(master.font.name, 'Arial');
    assert.equal(master.font.size, 12);
    assert.equal(master.value, 'Hello, World!');
    assert.equal(cells.getCell('B5').isMerged, false);
    for (const name of ['By cells', 'By numbers']) {
      const other = copy.getWorksheet(name);
      const follower = other.getCell('M12');
      assert.equal(follower.master, other.getCell('K10'));
      assert.equal(follower.value, 'Group');
      assert.equal(follower.master.font.bold, true);
    }
  }
}
console.log(
  'Checked date display, linked and unlinked styles and both merge overloads in four transfers',
);
