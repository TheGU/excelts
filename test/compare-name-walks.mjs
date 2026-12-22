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
const ExcelTS = referenceOnly ? undefined : await import('excelts');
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

for (const Lib of libraries) assert.deepEqual(exercise(Lib), expected);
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
console.log(
  `Verified named range walks, live edits, ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves`,
);
