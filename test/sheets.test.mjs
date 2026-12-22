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

test('worksheet creation accepts legacy tab colors and snapshots them before registration', async () => {
  const book = new Workbook();
  const color = { theme: 4, tint: 0.25 };
  book.addWorksheet('Red', 'FFFF0000');
  book.addWorksheet('Blue', { argb: '0000ff' });
  book.addWorksheet('Theme', color);
  book.addWorksheet('Indexed', { indexed: 5 });
  color.theme = 2;
  const expected = [
    { argb: 'FFFF0000' },
    { argb: 'FF0000FF' },
    { theme: 4, tint: 0.25 },
    { indexed: 5 },
  ];
  assert.deepEqual(
    book.worksheets.map((s) => s.properties.tabColor),
    expected,
  );
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    loaded.worksheets.map((s) => s.properties.tabColor),
    expected,
  );
  for (const invalid of ['xyz', { argb: 'FFFF0000', indexed: 3 }, { theme: 20 }])
    assert.throws(() => book.addWorksheet('Bad', invalid), RangeError);
  assert.equal(book.nextId, 5);
});

test('initial filters use the same validation and editable endpoints as worksheet assignments', async () => {
  const book = new Workbook();
  const autoFilter = { from: 'B2', to: { row: 4, column: 6 } };
  const sheet = book.addWorksheet('Filtered', { autoFilter, state: 'hidden' });
  book.addWorksheet('Other', { autoFilter: 'A1:C2' });
  assert.deepEqual(sheet.autoFilter, autoFilter);
  sheet.autoFilter.to.row = 6;
  assert.throws(() => book.addWorksheet('Bad', { autoFilter: 'Z5:A1' }), RangeError);
  assert.equal(book.nextId, 3);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('Filtered').autoFilter, 'B2:F6');
  assert.equal(copy.getWorksheet('Filtered').state, 'hidden');
  assert.equal(copy.getWorksheet('Other').autoFilter, 'A1:C2');
});
