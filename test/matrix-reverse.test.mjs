import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

function sample() {
  const book = new Workbook();
  book.addWorksheet('Data');
  book.addWorksheet('Other');
  const matrix = book.definedNames.getMatrix('Report');
  matrix.template = { memo: { value: 'original' } };
  matrix.addCell('Other!D1');
  const grid = matrix.findSheet({ sheetName: 'Data' }, true);
  return { book, matrix, grid };
}

test('reverse rejects displaced named addresses before removing points or row metadata', () => {
  for (const onGrid of [false, true]) {
    const { book, matrix, grid } = sample();
    matrix.addCell('Data!A1');
    matrix.addCell(onGrid ? 'Data!D4' : 'Data!D1');
    const view = onGrid ? grid : grid[1];
    view.length = 7;
    grid[1][1].memo.value = 'keep';
    const before = book.definedNames.model;
    assert.throws(() => view.reverse(), /Mismatched matrix address/);
    assert.deepEqual(book.definedNames.model, before);
    assert.equal(grid[1][1].memo.value, 'keep');
    assert.deepEqual(Object.keys(view), ['1', '4']);
    assert.equal(view.length, 7);
  }
});

test('reverse moves blank row widths around the fixed center and leaves held rows attached to coordinates', async () => {
  const { book, matrix, grid } = sample();
  grid.push(undefined, new Array(4), [], undefined, new Array(6), undefined, undefined);
  matrix.addCell('Data!C3');
  const center = grid[3];
  center.length = 7;
  center[3].memo.value = 'edited';
  const held = grid[1];
  assert.equal(grid.reverse(), grid);
  assert.deepEqual(
    grid.map((row) => row.length),
    [, , 6, 7, 0, 4, ,],
  );
  assert.equal(held.length, 0);
  assert.equal(center.reverse(), center);
  assert.equal(center[3].memo.value, 'edited');
  assert.equal(grid.reverse(), grid);
  assert.equal(held.length, 4);
  assert.deepEqual(
    grid.map((row) => row.length),
    [, 4, 0, 7, 6, , ,],
  );
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.getRanges('Report').ranges.sort(), [
    'Data!$C$3',
    'Other!$D$1',
  ]);
});

test('reverse respects reserved slot zero and can be borrowed by plain arrays', () => {
  const { grid } = sample();
  assert.equal(grid.reverse(), grid);
  grid.length = 1;
  assert.equal(grid.reverse(), grid);
  grid.push([]);
  assert.throws(() => grid.reverse(), RangeError);
  assert.deepEqual(Object.keys(grid), ['1']);
  const plain = [1, , 3, 4];
  assert.equal(grid.reverse.call(plain), plain);
  assert.deepEqual(plain, [4, 3, , 1]);
});

test('reverse keeps a full-height sparse grid compact and restores every band', () => {
  const { grid } = sample();
  grid.length = 1048577;
  grid.fill(new Array(16385), 1, 900001);
  grid.fill([], 900001, 1048576);
  grid.reverse();
  assert.equal(grid[1].length, 0);
  assert.equal(grid[148576].length, 16385);
  assert.equal(grid[1048575].length, 16385);
  assert.equal(grid[1048576], undefined);
  grid.reverse();
  assert.equal(grid[900000].length, 16385);
  assert.equal(grid[900001].length, 0);
});
