import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, Anchor } from 'excelts';

test('column lookup, stable identity, key precedence, and width mutation', () => {
  const sheet = new Workbook().addWorksheet('Sheet');
  sheet.columns = [
    { key: 'name', width: 12 },
    { key: 'A', header: 'Title' },
  ];
  const first = sheet.getColumn(1);
  assert.equal(sheet.getColumn('name'), first);
  assert.equal(first.letter, 'A');
  assert.equal(sheet.getColumn('A').number, 2);
  first.width = 22;
  assert.equal(sheet.columns[0].width, 22);
  assert.equal(sheet.getColumn('name').width, 22);
  assert.throws(() => {
    first.width = 300;
  }, RangeError);
  assert.equal(first.width, 22);
});

test('width edits leave changed headers untouched and reset independently', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ header: 'Initial', key: 'title', width: 10 }];
  sheet.getCell('A1').value = 'Edited';
  const column = sheet.getColumn('title');
  column.width = 25;
  assert.equal(sheet.getCell('A1').value, 'Edited');
  assert.equal(sheet.getColumn('A'), column);
  assert.equal(column.header, 'Initial');
  assert.equal(column.key, 'title');
  column.width = undefined;
  assert.equal(sheet.getColumn(1).width, undefined);
  assert.throws(() => sheet.getColumn('notFound'), RangeError);
  assert.throws(() => sheet.getColumn(16385), RangeError);
  assert.equal(sheet.getColumn('D').number, 4);
  assert.equal(sheet.getColumn(4).width, undefined);
});

test('a zero width is kept through saves and leaves anchors finite', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const column = sheet.getColumn(2);
  column.width = 0;
  assert.equal(column.width, 0);
  assert.equal(column.isCustomWidth, true);
  for (const bad of [-1, NaN, Infinity, 256]) assert.throws(() => (column.width = bad), RangeError);
  const anchor = new Anchor(sheet, { col: 1.5, row: 0 });
  assert.deepEqual([anchor.nativeCol, anchor.nativeColOff, anchor.col], [1, 0, 1]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getColumn(2).width, 0);
  const modelCopy = new Workbook();
  modelCopy.model = copy.model;
  assert.equal(modelCopy.getWorksheet().getColumn(2).width, 0);
});
