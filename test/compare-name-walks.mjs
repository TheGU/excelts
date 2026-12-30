#!/usr/bin/env node
// Compare named range registration and live matrix traversal.
// Usage: node test/compare-name-walks.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function walk(matrix) {
  const result = [];
  matrix.forEach((cell) => result.push(`${cell.sheetName}!${cell.address}`));
  return result;
}

function exercise(Lib) {
  const book = new Lib.Workbook();
  for (const name of ['Zeta', '10', '02', '2', 'Alpha']) book.addWorksheet(name);
  const names = book.definedNames;
  names.getMatrix('Area'); // Register first, before later names.
  names.add('10!$B$2', 'Other');
  names.add('Zeta!$D$3', 'Area');
  names.add('Zeta!$A$1', 'Area');
  names.add('Zeta!$C$1', 'Area');

  names.add('02!$E$1', 'Area');
  names.add('2!$B$2', 'Area');

  const registryOrder = Object.keys(names.matrixMap);
  const ranges = names.getRanges('Area').ranges;
  const initial = walk(names.getMatrix('Area'));

  // A nested walk gets its own traversal while the outer walk sees additions
  // in later coordinates and skips the removed coordinate.
  const matrix = names.getMatrix('Area');
  const outer = [];
  let nested;
  matrix.forEach((cell) => {
    outer.push(`${cell.sheetName}!${cell.address}`);
    if (cell.sheetName === 'Zeta' && cell.address === 'A1') {
      matrix.addCell('Zeta!$B$1');
      matrix.addCell('Zeta!$A$2');
      matrix.addCell('Zeta!$A$4');
      matrix.addCell('Zeta!$F$1');
      matrix.addCell('02!$E$2');
      matrix.addCell('Alpha!$A$1');
      matrix.removeCellEx({ sheetName: 'Zeta', row: 1, col: 3, address: 'C1' });
      nested = walk(matrix);
    }
  });

  const changingBook = new Lib.Workbook();
  changingBook.addWorksheet('S');
  changingBook.definedNames.add('S!$A$1', 'First');
  changingBook.definedNames.add('S!$B$1', 'Second');
  const namesDuringWalk = [];
  changingBook.definedNames.forEach((name, cell) => {
    namesDuringWalk.push(`${name}:${cell.address}`);
    if (name === 'First') changingBook.definedNames.add('S!$C$1', 'Added');
  });

  return { registryOrder, ranges, initial, outer, nested, namesDuringWalk };
}

function exerciseTrailingHoles(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  names.add('Data!A1', 'Walk');
  names.add('Data!D1', 'Walk');
  names.add('Data!B4', 'Walk');
  const matrix = names.getMatrix('Walk');
  matrix.removeCellEx({ sheetName: 'Data', row: 1, col: 4 });
  matrix.removeCellEx({ sheetName: 'Data', row: 4, col: 2 });
  const grid = matrix.sheets.Data;
  const lengthsAfterRemoval = { row: grid[1].length, last: grid[4].length, grid: grid.length };
  const first = [];
  matrix.forEach((cell) => {
    first.push(cell.address);
    if (cell.address === 'A1') {
      matrix.addCell('Data!C1');
      matrix.addCell('Data!C3');
    }
  });
  const second = walk(matrix).map((entry) => entry.slice(entry.indexOf('!') + 1));
  // Direct deletion exercises the same holes without a splice operation.
  names.add('Data!F2', 'Walk');
  delete grid[2][6];
  assert.equal(grid[2].length, 7);
  assert.deepEqual(Object.keys(grid[2]), []);
  grid[1].length = 8;
  grid.length = 9;
  const expanded = matrix.map((cell) => {
    if (cell.address === 'A1') {
      matrix.addCell('Data!F1');
      matrix.addCell('Data!D7');
    }
    return cell.address;
  });
  assert.deepEqual(expanded, ['A1', 'C1', 'F1', 'C3', 'D7']);
  grid[1].length = 4;
  grid.length = 4;
  assert.equal(grid[1].length, 4);
  assert.deepEqual(Object.keys(grid), ['1', '2', '3']);
  const afterDirectDelete = walk(matrix).map((entry) => entry.slice(entry.indexOf('!') + 1));
  return { lengthsAfterRemoval, first, second, afterDirectDelete };
}

const expected = {
  registryOrder: ['Area', 'Other'],
  ranges: ['2!$B$2', 'Zeta!$A$1', 'Zeta!$C$1', 'Zeta!$D$3', '02!$E$1'],
  initial: ['2!B2', 'Zeta!A1', 'Zeta!C1', 'Zeta!D3', '02!E1'],
  outer: ['2!B2', 'Zeta!A1', 'Zeta!B1', 'Zeta!A2', 'Zeta!D3', '02!E1', '02!E2'],
  nested: [
    '2!B2',
    'Zeta!A1',
    'Zeta!B1',
    'Zeta!F1',
    'Zeta!A2',
    'Zeta!D3',
    'Zeta!A4',
    '02!E1',
    '02!E2',
    'Alpha!A1',
  ],
  namesDuringWalk: ['First:A1', 'Second:B1'],
};

// Known difference: ExcelJS leaves a sheet name starting with a digit bare, which
// does not resolve. ExcelTS quotes it.
for (const Lib of libraries)
  assert.deepEqual(exercise(Lib), {
    ...expected,
    ...(Lib === ExcelTS && {
      ranges: expected.ranges.map((ref) => ref.replace(/^(2|02)!/, "'$1'!")),
    }),
  });
const sparseExpected = {
  lengthsAfterRemoval: { row: 5, last: 3, grid: 5 },
  first: ['A1', 'C1', 'C3'],
  second: ['A1', 'C1', 'C3'],
  afterDirectDelete: ['A1', 'C1', 'C3'],
};
for (const Lib of libraries) assert.deepEqual(exerciseTrailingHoles(Lib), sparseExpected);
function checkOrder(book) {
  const names = book.definedNames;
  assert.deepEqual(names.getNames('Data!B2'), ['Earlier', 'Later']);
  assert.deepEqual(names.model, [
    { name: 'Earlier', ranges: ['Data!$B$2', 'Data!$D$4'] },
    { name: 'Later', ranges: ['Data!$B$2'] },
  ]);
  const seen = [];
  names.forEach((name, cell) => seen.push(name + ' ' + cell.address));
  assert.deepEqual(seen, ['Earlier B2', 'Earlier D4', 'Later B2']);
}

for (const Writer of libraries) {
  const book = new Writer.Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  names.getMatrix('Earlier');
  names.add('Data!B2', 'Later');
  names.add('Data!D4', 'Earlier');
  names.remove('Data!D4', 'Earlier');
  names.add('Data!D4', 'Earlier');
  names.add('Data!B2', 'Earlier');
  checkOrder(book);
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    checkOrder(copy);
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries) checkOrder(await new Next.Workbook().xlsx.load(saved));
  }
}

for (const Writer of libraries) {
  const book = new Writer.Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  names.add('Data!A1', 'Sparse');
  names.add('Data!D1', 'Sparse');
  names.add('Data!B4', 'Sparse');
  const matrix = names.getMatrix('Sparse');
  matrix.removeCellEx({ sheetName: 'Data', row: 1, col: 4 });
  matrix.removeCellEx({ sheetName: 'Data', row: 4, col: 2 });
  matrix.addCell('Data!C1');
  matrix.addCell('Data!C3');
  const expectedRanges = ['Data!$A$1', 'Data!$C$1', 'Data!$C$3'];
  assert.deepEqual(names.getRanges('Sparse').ranges, expectedRanges);
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(copy.definedNames.getRanges('Sparse').ranges, expectedRanges);
    const grid = copy.definedNames.getMatrix('Sparse').sheets.Data;
    assert.deepEqual([grid.length, grid[1].length, Object.keys(grid)], [4, 4, ['1', '3']]);
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries)
      assert.deepEqual(
        (await new Next.Workbook().xlsx.load(saved)).definedNames.getRanges('Sparse').ranges,
        expectedRanges,
      );
  }
}
console.log(
  `Verified named range walks, live edits, ${2 * libraries.length ** 2} transfers and ${2 * libraries.length ** 3} second saves`,
);
