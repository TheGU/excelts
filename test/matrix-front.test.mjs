import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

function setup() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Budget');
  const grid = matrix.findSheet({ sheetName: 'Data' }, true);
  return { book, sheet, matrix, grid };
}
const point = (row, col) => ({ sheetName: 'Data', row, col });

test('front edits retain holes and distinguish an empty row from a missing one', () => {
  const { grid } = setup();
  assert.equal(grid.shift(), undefined);
  assert.equal(grid.unshift(), 0);
  assert.equal(grid.unshift(undefined), 1);
  assert.equal(0 in grid, false);
  assert.equal(grid.shift(), undefined);
  assert.equal(grid.length, 0);
  grid.length = 6;
  grid[2] = new Array(3);
  grid[4] = new Array(5);
  assert.equal(grid.shift(), undefined);
  assert.deepEqual(
    grid.map((r) => r.length),
    [, 3, , 5, ,],
  );
  assert.equal(grid.unshift(undefined, []), 7);
  assert.deepEqual(
    grid.map((r) => r.length),
    [, 0, , 3, , 5, ,],
  );
  assert.throws(() => grid.shift(), RangeError);
  assert.deepEqual(
    grid.map((r) => r.length),
    [, 0, , 3, , 5, ,],
  );
  const row = grid[1];
  assert.equal(row.unshift(undefined, point(1, 1)), 2);
  assert.equal(row[1].address, 'A1');
  assert.equal(row.unshift(), 2);
  assert.equal(row.unshift(undefined), 3);
  assert.equal(row[2].address, 'B1');
  assert.equal(row.shift(), undefined);
  assert.equal(row[1].address, 'A1');
  assert.throws(() => row.shift(), RangeError);
  assert.equal(row[1].address, 'A1');
});

test('front edits move only this name and update cached addresses and saved references', async () => {
  const { grid, sheet, book, matrix } = setup();
  book.addWorksheet('Other');
  matrix.template = { info: { count: 0 } };
  matrix.addCell('Data!C4');
  matrix.addCell('Other!C4');
  book.definedNames.add('Data!C4', 'Unrelated');
  const cached = grid[4][3];
  cached.info.count = 7;
  const held = grid[4];
  grid.shift();
  assert.equal(held.length, 0);
  assert.equal(grid[3][3], cached);
  assert.equal(cached.$col$row, '$C$3');
  grid[3].shift();
  assert.equal(grid[3][2], cached);
  assert.equal(cached.address, 'B3');
  assert.equal(grid.unshift(undefined, [, point(1, 1)]), 6);
  assert.equal(grid[5][2], cached);
  assert.equal(cached.address, 'B5');
  assert.equal(cached.info.count, 7);
  assert.equal(sheet.rowCount, 0);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.getRanges('Budget').ranges.sort(), [
    'Data!$A$1',
    'Data!$B$5',
    'Other!$C$4',
  ]);
  assert.deepEqual(copy.definedNames.getNames('Data!C4'), ['Unrelated']);
});

test('late front insertion failures preserve names, lengths and empty widths', () => {
  const { grid, matrix, book } = setup();
  matrix.addCell('Data!B2');
  grid[4] = new Array(8);
  const row = grid[2],
    previous = book.definedNames.model;
  const failure = new Error('bad input');
  const broken = [];
  Object.defineProperty(broken, 1, {
    get() {
      throw failure;
    },
  });
  assert.throws(() => grid.unshift([]), RangeError);
  assert.throws(() => grid.unshift(undefined, [], broken), failure);
  assert.throws(() => grid.unshift(undefined, [], [, point(3, 1)]), RangeError);
  assert.throws(() => row.unshift(undefined, point(2, 1), point(3, 2)), RangeError);
  assert.deepEqual(book.definedNames.model, previous);
  assert.deepEqual(
    grid.map((r) => r.length),
    [, , 3, , 8],
  );
  assert.equal(row[2].address, 'B2');
});

test('front operations use the receiver and check bounded lengths before moving slots', () => {
  const { grid } = setup();
  grid.push(undefined, []);
  const { shift, unshift } = grid;
  const plain = [1, , 3];
  assert.equal(shift.call(plain), 1);
  assert.equal(unshift.call(plain, 1, 2), 4);
  assert.deepEqual(plain, [1, 2, , 3]);
  const row = grid[1];
  row.length = 16385;
  grid.length = 1048577;
  for (const view of [grid, row]) {
    const length = view.length;
    assert.throws(() => unshift.call(view, undefined), RangeError);
    assert.equal(view.length, length);
  }
  assert.equal(shift.call(row), undefined);
  assert.equal(unshift.call(row, undefined), 16385);
  assert.equal(0 in row, false);
});

test('front edits shift a full-height band without creating worksheet rows', () => {
  const { grid, matrix, sheet } = setup();
  matrix.addCell('Data!A2:A1048576');
  grid.shift();
  assert.equal(grid.length, 1048576);
  assert.equal(grid[1][1].address, 'A1');
  assert.equal(grid[1048575][1].address, 'A1048575');
  assert.equal(grid.unshift(undefined), 1048577);
  assert.equal(1 in grid, false);
  assert.equal(grid[1048576][1].address, 'A1048576');
  assert.equal(sheet.rowCount, 0);
});
