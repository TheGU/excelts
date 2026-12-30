#!/usr/bin/env node
// Compare CellMatrix creation on ordinary arrays and live matrix views.
// Usage: node test/compare-matrix-arrays.mjs /tmp/excelts-reference [--reference]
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

const point = (sheetName, row, col, address) => ({ sheetName, row, col, address });
const coordinates = (cell) =>
  cell && {
    sheetName: cell.sheetName,
    row: Number(cell.row),
    col: Number(cell.col),
    address: cell.address,
  };

async function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  const emptyBook = new Lib.Workbook();
  const empty = emptyBook.definedNames.getMatrix('EmptyWorkbook');
  const scratchRows = [];
  const rowOnly = { row: 4 };
  const scratchRow = empty.findSheetRow(scratchRows, rowOnly, true);
  const scratchRowAgain = empty.findSheetRow(scratchRows, { row: '4' }, true);
  assert.equal(scratchRow, scratchRows[4]);
  assert.equal(scratchRowAgain, scratchRow);
  assert.deepEqual(Object.keys(scratchRows), ['4']);
  assert.deepEqual(emptyBook.definedNames.model, [], 'scratch rows do not register a defined name');
  assert.equal(emptyBook.worksheets.length, 0, 'scratch rows work without a worksheet');
  const numericGrid = [];
  const numericRow = empty.findSheetRow(
    numericGrid,
    { row: 2, col: 3, sheetName: 'Elsewhere', address: 'C2' },
    true,
  );
  assert.equal(numericRow, numericGrid[2]);
  const canonicalGrid = [];
  const canonicalRow = empty.findSheetRow(
    canonicalGrid,
    { row: '6', col: '2', sheetName: 'Elsewhere', address: 'B6' },
    true,
  );
  assert.equal(canonicalRow, canonicalGrid[6]);
  assert.equal(
    empty.findSheetRow(canonicalGrid, { row: 5 }, false),
    undefined,
    'read misses do not allocate',
  );
  assert.equal(5 in canonicalGrid, false);
  const plain = [];
  const plainPoint = { ...point('Data', '2', '3', 'C2'), $col$row: '$C$2' };
  assert.equal(names.getMatrix('Plain').findCell('Data!C2'), undefined);
  assert.equal(names.getRanges('Plain').ranges.length, 0);
  assert.equal(names.getMatrix('Plain').findRowCell(plain, plainPoint, false), undefined);
  const created = names.getMatrix('Plain').findRowCell(plain, plainPoint, true);
  assert.deepEqual(coordinates(created), { sheetName: 'Data', row: 2, col: 3, address: 'C2' });
  assert.equal(plain[3], created);
  assert.equal(created, plainPoint);
  assert.equal(names.getRanges('Plain').ranges.length, 0, 'ordinary arrays do not register names');
  assert.equal(names.getMatrix('Plain').findCell('Data!C2'), undefined);
  assert.equal(names.getMatrix('Plain').findRowCell(plain, plainPoint, false), created);

  const scratch = names.getMatrix('Plain');
  for (const col of [3, '3']) {
    const address = { ...plainPoint, col };
    for (const [label, missing] of [
      ['zero', 0],
      ['false', false],
      ['empty string', ''],
      ['null', null],
      ['undefined', undefined],
      ['NaN', NaN],
    ]) {
      const row = [];
      row[3] = missing;
      row[4] = 'keep';
      assert.equal(scratch.findRowCell(row, address, false), undefined, `${label} is a read miss`);
      assert.equal(row[3], missing, `${label} remains untouched on a read`);
      assert.ok(3 in row);
      assert.equal(scratch.findRowCell(row, address, true), address);
      assert.equal(row[3], address, `${label} is replaced on creation`);
      assert.equal(row[4], 'keep', 'creation leaves neighboring slots alone');
      assert.equal(names.getRanges('Plain').ranges.length, 0);
    }

    for (const existing of [1, true, 'present', { marker: col }]) {
      const row = [];
      row[3] = existing;
      assert.equal(scratch.findRowCell(row, address, false), existing);
      assert.equal(scratch.findRowCell(row, address, true), existing);
      assert.equal(row[3], existing, 'truthy caller values retain identity');
    }
  }

  scratch.template = { extra: { values: [1] } };
  const second = scratch.findRowCell(plain, point('Data', 2, 4, 'D2'), true);
  second.extra.values.push(2);
  assert.deepEqual(scratch.template.extra.values, [1]);
  assert.deepEqual(names.model, []);
  const matrix = names.getMatrix('Registered');
  matrix.addCell('Data!A4');
  const liveGrid = matrix.sheets.Data;
  const liveScratchRow = matrix.findSheetRow(liveGrid, { row: 5, sheetName: 'Data' }, true);
  assert.equal(liveScratchRow, liveGrid[5]);
  assert.equal(matrix.findSheetRow(liveGrid, { row: 5 }, false), liveScratchRow);
  const liveRow = matrix.sheets.Data[4];
  const registeredPoint = point('Data', 4, 5, 'E4');
  assert.equal(matrix.findRowCell(liveRow, registeredPoint, false), undefined);
  const registered = matrix.findRowCell(liveRow, registeredPoint, true);
  assert.deepEqual(coordinates(registered), { sheetName: 'Data', row: 4, col: 5, address: 'E4' });
  assert.deepEqual(
    matrix.map((cell) => cell.address),
    ['A4', 'E4'],
  );

  matrix.template = { meta: { tags: ['seed'] } };
  matrix.addCell('Data!G4');
  const templateCell = matrix.findCell('Data!G4');
  assert.deepEqual(templateCell.meta, { tags: ['seed'] });
  assert.notEqual(templateCell.meta, matrix.template.meta);
  templateCell.meta.tags.push('local');
  assert.deepEqual(matrix.template.meta.tags, ['seed']);
  assert.equal(sheet.rowCount, 0, 'matrix operations do not allocate worksheet cells');
  const bytes = await book.xlsx.writeBuffer();
  return { bytes };
}

function check(copy) {
  assert.deepEqual(Object.keys(copy.definedNames.matrixMap), ['Registered']);
  assert.deepEqual(
    copy.definedNames
      .getMatrix('Registered')
      .map((cell) => [cell.sheetName, Number(cell.row), Number(cell.col), cell.address]),
    [
      ['Data', 4, 1, 'A4'],
      ['Data', 4, 5, 'E4'],
      ['Data', 4, 7, 'G4'],
    ],
  );
  assert.equal(copy.worksheets[0].rowCount, 0);
}

for (const Writer of libraries) {
  const { bytes } = await exercise(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    check(copy);
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries) check(await new Next.Workbook().xlsx.load(saved));
  }
}
console.log(
  `Verified ordinary and registered matrix arrays across ${libraries.length ** 2} transfers and ${libraries.length ** 3} second reads`,
);
