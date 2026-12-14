import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

test('sheet order, removal, ID reuse and lookup follow ExcelJS', () => {
  const book = new Workbook();
  const a = book.addWorksheet();
  const b = book.addWorksheet('Notes');
  const c = book.addWorksheet();
  assert.deepEqual([a.name, b.name, c.name], ['sheet1', 'Notes', 'sheet3']);
  assert.equal(book.getWorksheet(2), b);
  assert.throws(() => book.addWorksheet('notes'), /Duplicate/);
  assert.equal(book.removeWorksheet('Notes'), undefined);
  assert.deepEqual(book.worksheets, [a, c]);
  const seen = [];
  book.eachSheet((sheet) => seen.push(sheet));
  assert.deepEqual(seen, [a, c]);
  const d = book.addWorksheet();
  assert.equal(d.id, 2);
  assert.equal(d.name, 'sheet2');
  assert.deepEqual(book.worksheets, [a, c, d]);
  assert.equal(book.getWorksheet(3), c);
  assert.equal(book.removeWorksheet(999), undefined);
});

test('getWorksheet() picks the lowest ID while iteration follows tab order', () => {
  const book = new Workbook();
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  const third = book.addWorksheet('Third');
  book.removeWorksheet(first.id);
  assert.equal(book.getWorksheet(), second);
  const fourth = book.addWorksheet('Fourth');
  assert.equal(book.getWorksheet(), fourth);
  const visits = [];
  book.eachSheet((sheet, id) => visits.push([sheet.name, id]));
  assert.deepEqual(visits, [
    [second.name, 2],
    [third.name, 3],
    [fourth.name, 1],
  ]);
  book.removeWorksheet('Fourth');
  book.removeWorksheet(2);
  book.removeWorksheet(3);
  assert.equal(book.getWorksheet(), undefined);
});
