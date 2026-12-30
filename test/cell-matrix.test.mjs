import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
import { MatrixShape } from '../lib/core/matrix-shape.js';

test('matrix lookups and edits share the live defined name without allocating worksheet cells', async () => {
  const b = new Workbook(),
    s = b.addWorksheet('Data'),
    names = b.definedNames,
    m = names.getMatrix('Area');
  assert.equal(names.getMatrix('Area'), m);
  assert.deepEqual(names.model, []);
  assert.equal(m.findCell('Data!B2'), undefined);
  assert.deepEqual(m.getCell('Data!B2'), {
    sheetName: 'Data',
    address: 'B2',
    row: 2,
    col: 2,
    $col$row: '$B$2',
  });
  m.addCell('Data!C2');
  m.addCellEx({ sheetName: 'Data', row: 3, col: 2 });
  m.getCellAt('Data', 3, 3);
  assert.deepEqual(names.getRanges('Alias', m), { name: 'Alias', ranges: ['Data!$B$2:$C$3'] });
  assert.equal(s.rowCount, 0);
  assert.deepEqual(
    m.map((c) => c.address),
    ['B2', 'C2', 'B3', 'C3'],
  );
  m.removeCellEx({ sheetName: 'Data', row: 2, col: 2 });
  assert.equal(m.findCellAt('Data', 2, 2), undefined);
  assert.equal(m.findCellEx('Data!B2', true).address, 'B2');
  assert.equal(m.getCellEx('Data!B2').address, 'B2');
  const copy = await new Workbook().xlsx.load(await b.xlsx.writeBuffer());
  assert.deepEqual(
    copy.definedNames.getMatrix('Area').map((c) => c.address),
    ['B2', 'C2', 'B3', 'C3'],
  );
});
test('named matrix tracks splices, deletion and sheet identity and supports sparse sheet helpers', () => {
  const b = new Workbook(),
    s = b.addWorksheet('Data'),
    m = b.definedNames.getMatrix('Rows');
  m.addCell('Data!D4');
  s.spliceRows(2, 0, ['new']);
  s.name = "O'Brien";
  const address = { sheetName: s.name, row: 5, col: 4 };
  const grid = m.findSheet(address, false);
  const row = m.findSheetRow(grid, address, false);
  assert.equal(row[4].address, 'D5');
  assert.equal(m.findRowCell(row, address, false).address, 'D5');
  assert.equal(m.findCell("'O''Brien'!D5").address, 'D5');
  b.removeWorksheet(s.id);
  b.addWorksheet(s.name);
  assert.equal(m.findCellAt(s.name, 5, 4), undefined);
  assert.throws(() => m.getCell('Missing!A1'), RangeError);
  assert.throws(() => m.getCell('A1'), RangeError);
});
test('large named areas stay sparse and point edits preserve neighboring addresses', () => {
  const b = new Workbook(),
    s = b.addWorksheet('Sheet');
  b.definedNames.add('Sheet!A1:B1048576', 'Large');
  const m = b.definedNames.getMatrix('Large');
  assert.equal(m.findCellAt('Sheet', 1048576, 2).address, 'B1048576');
  m.removeCellEx('Sheet!A500');
  assert.equal(m.findCell('Sheet!A500'), undefined);
  assert.equal(m.findCell('Sheet!A501').row, 501);
  assert.equal(s.rowCount, 0);
  assert.throws(() => m.getCell('Sheet!A0'), RangeError);
  assert.throws(() => m.getCell('Sheet!A1:A5'), RangeError);
  assert.equal(m.findCellAt('Sheet', 1, 1).address, 'A1');
});

test('low-level sparse views support one-based queries and deliberate creation', () => {
  const b = new Workbook(),
    s = b.addWorksheet('Data'),
    m = b.definedNames.getMatrix('View');
  const p = { sheetName: 'Data', row: 4, col: 3 };
  assert.equal(m.findSheet(p, false), undefined);
  const sheet = m.findSheet(p, true);
  assert.equal(m.findSheetRow(sheet, p, false), undefined);
  const row = m.findSheetRow(sheet, p, true);
  assert.equal(m.findRowCell(row, p, false), undefined);
  assert.equal(m.findRowCell(row, p, true).address, 'C4');
  assert.equal(m.findCell('Data!C4').address, 'C4');
  assert.equal(s.rowCount, 0);
  b.definedNames.add('Data!A1:A1048576', 'View');
  const large = m.findSheet(p, false);
  assert.equal(large[1048576][1].address, 'A1048576');
  assert.equal(large[1048576][2], undefined);
  assert.equal(large[4][3].address, 'C4');
  assert.equal(s.rowCount, 0);
});

test('direct splices move one matrix or every name without changing the worksheet', () => {
  const b = new Workbook(),
    s = b.addWorksheet('Data'),
    other = b.addWorksheet('Other');
  const names = b.definedNames,
    m = names.getMatrix('Sample');
  m.addCell('Data!A1:B2');
  m.addCellEx({ sheetName: 'Data', top: 3, bottom: 3, left: 3, right: 3 });
  m.addCell('Other!A2');
  names.add('Data!C3', 'Second');
  m.spliceRows('Data', 2, 0, 1);
  names.normaliseMatrix(m, 'Data');
  names.spliceColumns('Data', 2, 0, 1);
  const cells = [];
  m.forEachInSheet('Data', (cell, row, col) => cells.push([cell.address, row, col]));
  assert.deepEqual(cells, [
    ['A1', 1, 1],
    ['C1', 1, 3],
    ['A3', 3, 1],
    ['C3', 3, 3],
    ['D4', 4, 4],
  ]);
  assert.deepEqual(names.getNames('Data!D3'), ['Second']);
  assert.equal(m.findCell('Other!A2').address, 'A2');
  m.spliceColumns('Data', 2, 1, 0);
  names.spliceRows('Data', 2, 1, 0);
  assert.equal(m.findCell('Data!C3').address, 'C3');
  assert.equal(s.rowCount + other.rowCount, 0);
});
test('named splices roll back all ranges on overflow and normalize foreign addresses', () => {
  const b = new Workbook(),
    s = b.addWorksheet('Data'),
    names = b.definedNames;
  names.add('Data!A4', 'Early');
  names.add('Data!Z1048576', 'Late');
  const before = names.model;
  assert.throws(() => names.spliceRows('Data', 1, 0, 1), RangeError);
  assert.throws(() => names.spliceColumns('Data', 1, 0, -1), RangeError);
  assert.deepEqual(names.model, before);
  const stale = { sheetName: 'Data', address: 'A1', row: 1, col: 1 };
  names.normaliseMatrix(
    {
      forEachInSheet(sheet, visit) {
        assert.equal(sheet, s.name);
        visit(stale, 4, 3);
      },
    },
    s.name,
  );
  assert.equal(stale.address, 'C4');
  assert.equal(stale.col, 3);
});

test('missing parents pass through low-level lookups and empty views survive repeat calls', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Area');
  const p = { sheetName: 'Data', row: 4, col: 3 };
  const absent = m.findSheet(p, false);
  assert.equal(m.findSheetRow(absent, p, false), undefined);
  assert.equal(m.findRowCell(undefined, p, false), undefined);
  const grid = m.findSheet(p, true);
  assert.equal(grid.length, 0);
  assert.equal(m.findSheet(p, false), grid);
  const row = m.findSheetRow(grid, p, true);
  assert.equal(m.findSheetRow(m.findSheet(p, false), p, false), row);
  assert.equal(grid.length, 5);
  assert.equal(row.length, 0);
  assert.deepEqual(book.definedNames.model, []);
});

test('retained named matrix arrays reflect edits, deletions, renames and sheet replacement', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Area');
  const p = { sheetName: 'Data', row: 4, col: 3 };
  const grid = m.findSheet(p, true);
  const row = m.findSheetRow(grid, p, true);
  m.findRowCell(row, p, true);
  m.addCell('Data!F4');
  m.addCell('Data!A6');
  assert.equal(row[6].address, 'F4');
  assert.equal(grid[6][1].address, 'A6');
  assert.deepEqual([grid.length, row.length], [7, 7]);
  assert.equal(6 in row, true);
  assert.equal(5 in grid, false);
  assert.equal(4 in row, false);
  m.removeCellEx(p);
  assert.equal(3 in row, false);
  assert.equal(row[3], undefined);
  assert.equal(m.findRowCell(row, p, false), undefined);
  sheet.name = 'Renamed';
  assert.equal(row[6].sheetName, 'Renamed');
  assert.equal(m.findSheet('Renamed!F4'), grid);
  book.removeWorksheet(sheet.id);
  const replacement = book.addWorksheet('Data');
  m.addCell('Data!F4');
  assert.equal(row[6], undefined);
  assert.notEqual(m.findSheet(p), grid);
  assert.throws(() => m.findRowCell(row, p, true), RangeError);
  assert.equal(m.findCell('Data!C4'), undefined);
  assert.equal(replacement.rowCount, 0);
});

test('retained matrix views stay sparse through whole-column edits and range replacement', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  names.add('Data!A1:B1048576', 'Area');
  const m = names.getMatrix('Area');
  const grid = m.findSheet('Data!A1');
  const end = grid[1048576];
  assert.equal(grid.length, 1048577);
  assert.equal(end[2].address, 'B1048576');
  m.removeCellEx('Data!B1048576');
  assert.equal(end[2], undefined);
  names.model = [{ name: 'Area', ranges: ['Data!$XFD$1048576'] }];
  assert.equal(end[16384], undefined);
  assert.equal(end[1].address, 'A1048576');
  const replacement = names.getMatrix('Area').sheets.Data[1048576];
  assert.equal(replacement[16384].address, 'XFD1048576');
  assert.equal(1 in replacement, false);
  assert.equal(sheet.rowCount, 0);
});

test('matrix helper creation rejects mismatched views and still accepts plain arrays', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  const m = names.getMatrix('Original');
  const other = names.getMatrix('Unrelated');
  const p = { sheetName: 'Data', row: 4, col: 3 };
  const grid = m.findSheet(p, true);
  const row = m.findSheetRow(grid, p, true);
  assert.throws(() => other.findSheetRow(grid, p, true), RangeError);
  assert.throws(() => other.findRowCell(row, p, true), RangeError);
  assert.throws(() => m.findRowCell(row, { ...p, row: 5 }, true), RangeError);
  assert.throws(() => m.findRowCell(undefined, p, true), TypeError);
  assert.throws(() => m.findSheetRow(undefined, p, true), TypeError);
  assert.deepEqual(names.model, []);
  const plain = [];
  const foreign = m.findSheetRow(plain, p, true);
  assert.equal(m.findRowCell(foreign, p, true).address, 'C4');
  assert.equal(plain[4][3].address, 'C4');
  assert.equal(row[3], undefined);
  assert.deepEqual(names.model, []);
  m.findRowCell(row, p, true);
  assert.equal(row[3].address, 'C4');
});

test('direct matrix row writes and deletes change named addresses and survive XLSX', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Selection');
  m.addCell('Data!C4');
  const grid = m.findSheet('Data!C4');
  const row = grid[4];
  delete row[3];
  assert.equal(m.findCell('Data!C4'), undefined);
  row[6] = { sheetName: 'Data', row: 4, col: 6, address: 'F4', $col$row: '$F$4' };
  assert.equal(m.findCell('Data!F4').address, 'F4');
  assert.equal(grid[4][6].address, 'F4');
  row[7] = { sheetName: 'Data', row: 4, col: 7, address: 'G4', $col$row: '$G$4' };
  row[7] = undefined;
  assert.equal(7 in row, false);
  assert.equal(row.length, 8);
  assert.equal(sheet.rowCount, 0);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.getRanges('Selection').ranges, ['Data!$F$4']);
});

test('named row enumeration is numeric, sparse and scoped to the current row and sheet', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  book.addWorksheet('Other');
  const m = book.definedNames.getMatrix('Selection');
  m.addCell('Data!XFD1048576');
  m.addCell('Data!B1:D1048576');
  m.addCell('Other!A1048576');
  const row = m.findSheet('Data!B1')[1048576];
  assert.deepEqual(Object.keys(row), ['2', '3', '4', '16384']);
  assert.equal(Object.hasOwn(row, 16384), true);
  assert.equal(Object.hasOwn(row, 1), false);
  assert.equal(Object.getOwnPropertyDescriptor(row, 3).value.address, 'C1048576');
  delete row[3];
  assert.deepEqual(
    Object.values(row).map((c) => c.address),
    ['B1048576', 'D1048576', 'XFD1048576'],
  );
  assert.equal(m.findCell('Data!C1048575').address, 'C1048575');
  assert.equal(sheet.rowCount, 0);
});

test('invalid or detached row assignments do not redirect or partially edit names', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Selection');
  const p = { sheetName: 'Data', row: 4, col: 3, address: 'C4', $col$row: '$C$4' };
  m.addCell('Data!C4');
  const row = m.findSheet(p)[4];
  const before = book.definedNames.model;
  for (const value of [
    null,
    1,
    { ...p, col: 2 },
    { ...p, row: 5 },
    { ...p, sheetName: 'Other' },
    { ...p, address: 'A1' },
    { ...p, $col$row: '$D$4' },
  ])
    assert.throws(() => {
      row[3] = value;
    }, RangeError);
  for (const col of [0, 16385])
    assert.throws(() => {
      row[col] = p;
    }, RangeError);
  assert.deepEqual(book.definedNames.model, before);
  book.removeWorksheet(sheet.id);
  book.addWorksheet('Data');
  m.addCell('Data!C4');
  assert.throws(() => {
    delete row[3];
  }, RangeError);
  assert.throws(() => {
    row[3] = p;
  }, RangeError);
  assert.deepEqual(book.definedNames.model, before);
});

test('truncating a named row removes only its tail and expanding it creates no names', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Area');
  m.addCell('Data!B2:F3');
  const row = m.findSheet('Data!D2')[2];
  row.length = 4;
  assert.deepEqual(Object.keys(row), ['2', '3']);
  assert.equal(Object.getOwnPropertyDescriptor(row, 'length').value, 4);
  assert.deepEqual(
    m.map((c) => c.address),
    ['B2', 'C2', 'B3', 'C3', 'D3', 'E3', 'F3'],
  );
  row.length = 16385;
  assert.equal(row.length, 16385);
  assert.equal(16384 in row, false);
  for (const size of [-1, 2.5, 16386])
    assert.throws(() => {
      row.length = size;
    }, RangeError);
  assert.equal(row[3].address, 'C2');
  row.length = 0;
  assert.deepEqual(
    m.map((c) => c.address),
    ['B3', 'C3', 'D3', 'E3', 'F3'],
  );
  assert.equal(row.length, 0);
});

test('matrix grids enumerate distinct live rows and retain explicitly created empty rows', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  book.addWorksheet('Other');
  const m = book.definedNames.getMatrix('Area');
  m.addCell('Data!D4:E5');
  m.addCell('Data!A2:B4');
  m.addCell('Other!B3:B8');
  m.addCell('Data!A1048576');
  const grid = m.findSheet('Data!A2');
  const empty = m.findSheetRow(grid, 'Data!A9', true);
  assert.deepEqual(Object.keys(grid), ['2', '3', '4', '5', '9', '1048576']);
  assert.equal(Object.hasOwn(grid, 6), false);
  assert.equal(Object.getOwnPropertyDescriptor(grid, 4).value[5].address, 'E4');
  assert.equal(grid[9], empty);
  delete grid[9];
  assert.equal(9 in grid, false);
  assert.equal(sheet.rowCount, 0);
});

test('deleting and truncating a matrix grid persist only surviving rows of that sheet and name', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  book.addWorksheet('Other');
  const m = book.definedNames.getMatrix('Area');
  m.addCell('Data!B2:C5');
  m.addCell('Other!A5');
  book.definedNames.add('Data!C5', 'Keep');
  const grid = m.findSheet('Data!B2');
  const held = m.findSheetRow(grid, 'Data!B3');
  m.findSheetRow(grid, 'Data!B9', true);
  delete grid[3];
  assert.equal(m.findCell('Data!C3'), undefined);
  assert.equal(held[2], undefined);
  assert.equal(grid.length, 10);
  grid.length = 5;
  assert.equal(9 in grid, false);
  assert.equal(grid.length, 5);
  assert.deepEqual(Object.keys(grid), ['2', '4']);
  grid.length = 1048577;
  assert.equal(grid.length, 1048577);
  assert.equal(1048576 in grid, false);
  assert.equal(sheet.rowCount, 0);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const result = copy.definedNames.getMatrix('Area');
  assert.deepEqual(result.map((c) => c.sheetName + '!' + c.address).sort(), [
    'Data!B2',
    'Data!B4',
    'Data!C2',
    'Data!C4',
    'Other!A5',
  ]);
  assert.deepEqual(copy.definedNames.getNames('Data!C5'), ['Keep']);
  grid.length = 0;
  assert.equal(grid.length, 0);
  assert.deepEqual(
    m.map((c) => c.address),
    ['A5'],
  );
});

test('whole matrix row replacement snapshots sparse addresses and preserves trailing holes', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Area');
  m.addCell('Data!B2:D3');
  const grid = m.findSheet('Data!B2');
  const replacement = new Array(8);
  replacement[1] = { sheetName: 'Data', row: 2, col: 1, address: 'A2' };
  replacement[5] = { sheetName: 'Data', row: 2, col: 5, address: 'E2' };
  grid[2] = replacement;
  delete replacement[1];
  assert.equal(grid[2][1].address, 'A2');
  assert.equal(grid[2].length, 8);
  grid[2] = grid[2];
  assert.deepEqual(
    m.map((c) => c.address),
    ['A2', 'E2', 'B3', 'C3', 'D3'],
  );
  grid[3] = [];
  assert.deepEqual(Object.keys(grid), ['2', '3']);
  assert.deepEqual(
    m.map((c) => c.address),
    ['A2', 'E2'],
  );
  grid[3] = undefined;
  assert.deepEqual(Object.keys(grid), ['2']);
});

test('matrix grid edits reject invalid rows, lengths and detached sheets before altering names', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Area');
  m.addCell('Data!B2:C4');
  const grid = m.findSheet('Data!B2');
  const before = book.definedNames.model;
  const good = { sheetName: 'Data', row: 2, col: 1, address: 'A2' };
  for (const invalid of [null, {}, new Array(16386), [good], [undefined, good, good], grid[3]])
    assert.throws(() => {
      grid[2] = invalid;
    }, RangeError);
  for (const n of [0, 1048577])
    assert.throws(() => {
      grid[n] = [];
    }, RangeError);
  for (const n of [-1, 1.5, 1048578])
    assert.throws(() => {
      grid.length = n;
    }, RangeError);
  assert.deepEqual(book.definedNames.model, before);
  book.removeWorksheet(sheet.id);
  book.addWorksheet('Data');
  m.addCell('Data!B2:C4');
  assert.throws(() => {
    delete grid[2];
  }, RangeError);
  assert.throws(() => {
    grid[2] = [];
  }, RangeError);
  assert.deepEqual(book.definedNames.model, before);
});

test('named matrix registries expose live sparse grids without allocating worksheet cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const notes = book.addWorksheet('Notes');
  const names = book.definedNames;
  const registry = names.matrixMap;
  assert.deepEqual(Object.keys(registry), []);
  const matrix = names.getMatrix('Area');
  const sheets = matrix.sheets;
  assert.equal(registry.Area, matrix);
  assert.deepEqual(Object.keys(sheets), []);
  names.add('Data!A1:B1048576', 'Area');
  names.add('Data!C3', 'Extra');
  assert.deepEqual(Object.keys(registry), ['Area', 'Extra']);
  assert.deepEqual(Object.keys(sheets), ['Data']);
  const grid = sheets.Data;
  assert.equal(grid, matrix.findSheet('Data!A1'));
  assert.equal(grid[1048576][2].address, 'B1048576');
  delete grid[1048576][2];
  assert.equal(matrix.findCell('Data!B1048576'), undefined);
  assert.equal(registry.Extra.sheets.Data[3][3].address, 'C3');
  names.remove('Data!C3', 'Extra');
  assert.deepEqual(Object.keys(registry.Extra.sheets), ['Data']);
  assert.equal(registry.Extra.sheets.Data[3]?.[3], undefined);
  const empty = matrix.findSheet('Notes!A1', true);
  assert.equal(sheets.Notes, empty);
  assert.equal(sheet.rowCount, 0);
  assert.equal(notes.rowCount, 0);
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(loaded.definedNames.matrixMap.Area.sheets.Data[1048576][1].address, 'A1048576');
  assert.equal(loaded.getWorksheet('Data').rowCount, 0);
});

test('matrix registries track worksheet identity, validation and model replacement', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  names.add('Data!C3', 'Selected');
  const registry = names.matrixMap;
  const sheets = registry.Selected.sheets;
  const old = sheets.Data;
  sheet.name = 'Renamed';
  assert.equal(sheets.Data, undefined);
  assert.equal(sheets.Renamed, old);
  assert.equal(old[3][3].sheetName, 'Renamed');
  assert.throws(() => {
    names.model = [{ name: 'broken name', ranges: ['Renamed!D4'] }];
  }, RangeError);
  assert.equal(sheets.Renamed, old);
  names.model = [
    { name: 'Selected', ranges: ['Renamed!$B$2'] },
    { name: 'More', ranges: ['Renamed!$F$7'] },
  ];
  assert.notEqual(registry, names.matrixMap);
  assert.equal(old[3][3].address, 'C3');
  assert.equal(old[2], undefined);
  const currentSheets = names.matrixMap.Selected.sheets;
  const currentGrid = currentSheets.Renamed;
  assert.equal(currentGrid[2][2].address, 'B2');
  assert.equal(names.matrixMap.More.sheets.Renamed[7][6].address, 'F7');
  book.removeWorksheet(sheet.id);
  assert.equal(currentSheets.Renamed, undefined);
  const replacement = book.addWorksheet('Renamed');
  names.add('Renamed!D4', 'Selected');
  assert.notEqual(names.matrixMap.Selected.sheets.Renamed, currentGrid);
  assert.equal(currentGrid[2], undefined);
  assert.equal(replacement.rowCount, 0);
});

test('matrix registry lookup treats inherited property names as ordinary keys and rejects replacement', () => {
  const book = new Workbook();
  book.addWorksheet('__proto__');
  const registry = book.definedNames.matrixMap;
  assert.equal(registry.constructor, undefined);
  for (const name of ['constructor', '__proto__', 'toString']) {
    book.definedNames.add('__proto__!D1', name);
    const matrix = registry[name];
    assert.equal(matrix.sheets.__proto__[1][4].address, 'D1');
    assert.throws(() => {
      matrix.sheets.__proto__ = [];
    }, TypeError);
    assert.throws(() => {
      delete registry[name];
    }, TypeError);
    assert.throws(() => {
      Object.setPrototypeOf(matrix.sheets, {});
    }, TypeError);
    assert.throws(() => {
      Object.defineProperty(registry, name, { value: 1 });
    }, TypeError);
    assert.throws(() => {
      Object.preventExtensions(registry);
    }, TypeError);
  }
  assert.deepEqual(Object.keys(registry), ['constructor', '__proto__', 'toString']);
});

test('matrix templates copy only on point creation and share mutable metadata across lookup paths', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Grid');
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  const template = { data: { labels: ['first'] }, amount: 1 };
  matrix.template = template;
  const a = matrix.getCell('Grid!A1');
  matrix.getCellAt('Grid', 1, 2);
  matrix.addCell('Grid!C1:D1');
  matrix.addCell('Grid!E1:E1');
  names.add('Grid!F1', 'Area');
  sheet.getCell('G1').name = 'Area';
  assert.deepEqual(
    matrix.map((cell) => cell.amount),
    [1, undefined, undefined, undefined, undefined, 1, 1],
  );
  assert.equal(matrix.sheets.Grid[1][1], a);
  assert.equal(matrix.findCellAt('Grid', 1, 1), a);
  assert.equal(matrix.getCell('Grid!B1').data, undefined);
  a.data.labels.push('edited');
  a.amount = 2;
  template.data.labels[0] = 'later';
  assert.deepEqual(matrix.getCell('Grid!H1').data.labels, ['later']);
  assert.deepEqual(matrix.findCell('Grid!F1').data.labels, ['first']);
  assert.deepEqual(matrix.sheets.Grid[1][1].data.labels, ['first', 'edited']);
  const seen = [];
  names.forEach((name, cell) => seen.push([name, cell.address, cell.amount]));
  assert.deepEqual(seen[0], ['Area', 'A1', 2]);
  matrix.template = undefined;
  assert.equal(matrix.getCell('Grid!I1').data, undefined);
  assert.equal(matrix.findCell('Grid!A1'), a);
});

test('template metadata follows validated splices and sheet identity and stays out of XLSX', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Grid');
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  matrix.template = {
    detail: { key: 'private-label' },
    row: 99,
    col: 4,
    sheetName: 'Wrong',
    address: 'D99',
    $col$row: '$D$99',
  };
  const cell = matrix.getCell('Grid!B2');
  assert.equal(cell.address, 'B2');
  assert.throws(() => {
    cell.row = 8;
  }, TypeError);
  assert.throws(() => {
    cell.address = 'B8';
  }, TypeError);
  names.spliceRows('Grid', 1, 0, 2);
  matrix.spliceColumns('Grid', 2, 0, 2);
  sheet.name = 'Renamed';
  assert.equal(cell.sheetName, 'Renamed');
  assert.equal(cell.address, 'D4');
  assert.equal(cell.$col$row, '$D$4');
  assert.equal(matrix.sheets.Renamed[4][4], cell);
  assert.equal(sheet.rowCount, 0);
  const bytes = await book.xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.definedNames.getMatrix('Area').findCell('Renamed!D4').detail, undefined);
  assert.ok(!JSON.stringify(book.model.definedNames).includes('private-label'));
  matrix.template = { detail: { key: 'new' } };
  names.spliceRows('Renamed', 4, 1, 0);
  assert.equal(matrix.findCell('Renamed!D4'), undefined);
  assert.equal(matrix.getCell('Renamed!D4').detail.key, 'new');
  book.removeWorksheet(sheet.id);
  book.addWorksheet('Renamed');
  matrix.template = undefined;
  assert.equal(matrix.getCell('Renamed!D4').detail, undefined);
});

test('template points follow truncation and stay with their original registry', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Label');
  matrix.template = { flag: true };
  matrix.addCell('Data!A1:A1048576');
  const cell = matrix.getCell('Data!B1048576');
  assert.equal(cell.flag, true);
  assert.equal(matrix.findCell('Data!A1048576').flag, undefined);
  assert.throws(() => names.spliceRows('Data', 1, 0, 1), RangeError);
  assert.equal(matrix.findCell('Data!B1048576'), cell);
  const grid = matrix.sheets.Data;
  grid[1048576] = grid[1048576];
  assert.equal(grid[1048576][2], cell);
  grid[1048576].length = 2;
  assert.equal(matrix.getCellAt('Data', 1048576, 2).flag, undefined);
  matrix.getCell('Data!C3');
  grid.length = 3;
  assert.equal(matrix.getCellAt('Data', 3, 3).flag, undefined);
  matrix.getCell('Data!B2');
  names.model = [{ name: 'Label', ranges: ['Data!B2'] }];
  assert.equal(matrix.findCell('Data!B2').flag, true);
  assert.deepEqual(matrix.template, { flag: true });
  const replacement = names.getMatrix('Label');
  assert.equal(replacement.findCell('Data!B2').flag, undefined);
  assert.equal(replacement.template, undefined);
  assert.equal(sheet.rowCount, 0);
});

test('a failed template copy leaves the name and earlier point intact', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Region');
  matrix.template = { status: 1 };
  const point = matrix.getCell('Data!A1');
  const loop = {};
  loop.self = loop;
  matrix.template = loop;
  assert.throws(() => matrix.addCell('Data!A2'), TypeError);
  assert.equal(matrix.findCell('Data!A2'), undefined);
  assert.equal(matrix.getCell('Data!A1'), point);
  assert.equal(point.status, 1);
});

test('cell name replacement prepares all metadata before removing old names', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Grid');
  const cell = sheet.getCell('D5');
  cell.name = 'Earlier';
  const first = book.definedNames.getMatrix('First');
  const second = book.definedNames.getMatrix('Second');
  first.template = { source: 'first' };
  second.template = { cycle: 1n };
  assert.throws(() => {
    cell.names = ['First', 'Second'];
  }, TypeError);
  assert.deepEqual(cell.names, ['Earlier']);
  assert.equal(first.findCell('Grid!D5'), undefined);
  second.template = { source: 'second' };
  cell.names = ['First', 'Second'];
  assert.equal(first.findCell('Grid!D5').source, 'first');
  assert.equal(second.findCell('Grid!D5').source, 'second');
});

test('registered names retain their position across empty matrices, removals and XLSX export', async () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  const first = names.getMatrix('First');
  names.getMatrix('Unused');
  names.add('Data!C3', 'Second');
  first.addCell('Data!C3');
  first.removeCellEx('Data!C3');
  first.addCell('Data!C3');
  for (const registry of [
    names,
    (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).definedNames,
  ]) {
    assert.deepEqual(registry.getNames('Data!C3'), ['First', 'Second']);
    assert.deepEqual(
      registry.model.map(({ name }) => name),
      ['First', 'Second'],
    );
    const seen = [];
    registry.forEach((name, c) => seen.push([name, c.address]));
    assert.deepEqual(seen, [
      ['First', 'C3'],
      ['Second', 'C3'],
    ]);
  }
});

test('matrix maps and name walks share worksheet property order and row-major coordinates', () => {
  const book = new Workbook();
  for (const sheet of ['Zeta', '10', '02', '2', 'Alpha']) book.addWorksheet(sheet);
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  for (const ref of ['Zeta!C3', '10!C1', '02!B8', '2!D3', 'Alpha!B1', 'Zeta!A2:A3', 'Zeta!C1'])
    names.add(ref, 'Area');
  const expected = [
    '2!D3',
    '10!C1',
    'Zeta!C1',
    'Zeta!A2',
    'Zeta!A3',
    'Zeta!C3',
    '02!B8',
    'Alpha!B1',
  ];
  assert.deepEqual(Object.keys(matrix.sheets), ['2', '10', 'Zeta', '02', 'Alpha']);
  const label = (c) => c.sheetName + '!' + c.address;
  assert.deepEqual(matrix.map(label), expected);
  const all = [];
  names.forEach((name, c) => all.push(label(c)));
  assert.deepEqual(all, expected);
  assert.ok(book.worksheets.every((s) => s.rowCount === 0));
});

test('matrix walks see in-bounds edits and freeze each row width when reached', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Walk');
  for (const ref of ['A1', 'C1', 'D3']) m.addCell('Data!' + ref);
  const visited = [];
  let nested;
  m.forEachInSheet('Data', (c, r, k) => {
    assert.deepEqual([c.row, c.col], [r, k]);
    visited.push(c.address);
    if (c.address === 'A1') {
      m.addCell('Data!B1');
      m.removeCellEx('Data!C1');
      m.addCell('Data!E1');
      m.addCell('Data!A2');
      m.addCell('Data!A4');
      m.addCell('Data!F3');
      nested = m.map((p) => p.address);
    }
  });
  assert.deepEqual(visited, ['A1', 'B1', 'A2', 'D3', 'F3']);
  assert.deepEqual(nested, ['A1', 'B1', 'E1', 'A2', 'D3', 'F3', 'A4']);
});

test('walks fix the list of names and sheets but consult a future sheet when reached', () => {
  const book = new Workbook();
  for (const k of ['Start', 'Next', 'Later']) book.addWorksheet(k);
  const names = book.definedNames;
  const m = names.getMatrix('Values');
  m.addCell('Start!A1');
  m.addCell('Next!C1');
  const seen = [];
  names.forEach((name, c) => {
    seen.push(name + ' ' + c.sheetName + '!' + c.address);
    if (c.sheetName === 'Start') {
      m.addCell('Next!B2');
      m.addCell('Later!A1');
      names.add('Next!D2', 'NewName');
    }
  });
  assert.deepEqual(seen, ['Values Start!A1', 'Values Next!C1', 'Values Next!B2']);
});

test('a sparse traversal can remove a huge pending region without visiting stale cells', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  names.add('Data!A1:XFD1048576', 'Huge');
  const seen = [];
  names.getMatrix('Huge').forEach((c) => {
    seen.push(c.address);
    assert.ok(seen.length <= 2);
    if (c.address === 'A1') {
      names.remove('Data!A1:XFD1048576', 'Huge');
      names.add('Data!XFD1048576', 'Huge');
    }
  });
  assert.deepEqual(seen, ['A1', 'XFD1048576']);
  assert.equal(book.getWorksheet().rowCount, 0);
});

test('deleting trailing points preserves sparse matrix lengths before any grid lookup', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  for (const cell of ['A1', 'D1', 'B4']) names.add('Data!' + cell, 'Area');
  names.remove('Data!D1', 'Area');
  names.removeAllNames('Data!B4');
  const m = names.getMatrix('Area');
  const grid = m.sheets.Data;
  assert.deepEqual([grid.length, grid[1].length, grid[4]?.length], [5, 5, 3]);
  assert.deepEqual(Object.keys(grid), ['1', '4']);
  assert.deepEqual(Object.keys(grid[4]), []);
  const seen = [];
  m.forEach((cell) => {
    seen.push(cell.address);
    if (cell.address === 'A1') {
      for (const point of ['C1', 'C3', 'E1', 'B5']) m.addCell('Data!' + point);
    }
  });
  assert.deepEqual(seen, ['A1', 'C1', 'C3']);
  assert.deepEqual(
    m.map((c) => c.address),
    ['A1', 'C1', 'E1', 'C3', 'B5'],
  );
});

test('all matrix views share explicit lengths and cuts without expanding a full sheet', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  names.add('Data!A1:XFD1048576', 'Area');
  names.remove('Data!A1:XFD1048576', 'Area');
  const m = names.getMatrix('Area');
  const grid = m.sheets.Data;
  assert.equal(grid.length, 1048577);
  assert.equal(grid[1048576].length, 16385);
  assert.equal(grid[500000].length, 16385);
  assert.deepEqual(names.model, []);
  const held = grid[2];
  grid[2].length = 0;
  assert.equal(held.length, 0);
  assert.equal(grid[2].length, 0);
  held.length = 5;
  assert.equal(grid[2].length, 5);
  delete grid[3];
  assert.equal(3 in grid, false);
  assert.equal(grid[4].length, 16385);
  grid.length = 5;
  assert.deepEqual(Object.keys(grid), ['1', '2', '4']);
  grid.length = 10;
  assert.equal(9 in grid, false);
  assert.deepEqual(names.model, []);
  assert.equal(sheet.rowCount, 0);
});

test('matrix splices move trailing gaps and truncate deleted rows independently of names', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Area');
  m.addCell('Data!F4');
  m.removeCellEx('Data!F4');
  const grid = m.sheets.Data;
  m.spliceRows('Data', 2, 1, 0);
  assert.equal(grid.length, 4);
  assert.deepEqual(Object.keys(grid), ['3']);
  m.spliceColumns('Data', 3, 2, 0);
  assert.equal(grid[3].length, 5);
  m.spliceRows('Data', 1, 0, 2);
  assert.equal(grid[5].length, 5);
  assert.equal(grid[1].length, 0);
  assert.equal(grid[2].length, 0);
  assert.deepEqual(book.definedNames.model, []);
});

test('sparse lengths and addresses agree with arrays through mixed rectangle and axis edits', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  const grid = matrix.findSheet('Data!A1', true);
  const expected = [];
  let seed = 0x2044;
  const pick = (n) => (seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0) % n;
  for (let i = 0; i < 400; i++) {
    const op = pick(9);
    const top = 1 + pick(10),
      left = 1 + pick(8);
    const bottom = top + pick(5),
      right = left + pick(4);
    const rect = { sheetName: 'Data', top, left, bottom, right };
    if (op <= 2) {
      names.addEx(rect, 'Area');
      for (let r = top; r <= bottom; r++)
        for (let c = left; c <= right; c++) (expected[r] ??= [])[c] = true;
    } else if (op === 3) {
      names.removeEx(rect, 'Area');
      for (let r = top; r <= bottom; r++)
        for (let c = left; c <= right; c++) delete expected[r]?.[c];
    } else if (op === 4) {
      delete grid[top];
      delete expected[top];
    } else if (op === 5) {
      grid.length = expected.length = top;
    } else if (op === 6) {
      if (expected[top]) grid[top].length = expected[top].length = right;
    } else if (op === 7) {
      const remove = pick(3),
        insert = pick(3);
      if (expected.length) {
        expected.splice(top, remove, ...Array.from({ length: insert }, () => []));
        matrix.spliceRows('Data', top, remove, insert);
      }
    } else {
      const remove = pick(3),
        insert = pick(3);
      expected.forEach((row) => row.splice(left, remove, ...new Array(insert).fill(null)));
      matrix.spliceColumns('Data', left, remove, insert);
    }
    assert.equal(grid.length, expected.length);
    assert.deepEqual(Object.keys(grid), Object.keys(expected));
    const points = [];
    expected.forEach((row, r) => {
      assert.equal(grid[r].length, row.length);
      row.forEach((present, c) => {
        if (present) points.push([r, c]);
      });
    });
    assert.deepEqual(
      matrix.map((cell) => [cell.row, cell.col]),
      points,
    );
  }
});

test('caller-owned rows skip falsy slots on read and replace them only on creation', () => {
  const book = new Workbook();
  const matrix = book.definedNames.getMatrix('Points');
  const point = { row: '2', col: '3', address: 'C2', $col$row: '$C$2' };
  for (const value of [0, false, '', null, NaN, undefined, 0n]) {
    const row = [];
    row[3] = value;
    assert.equal(matrix.findRowCell(row, point, false), undefined);
    assert.equal(row[3], value);
    assert.ok(3 in row);
    assert.equal(matrix.findRowCell(row, point, true), point);
    assert.equal(row[3], point);
  }
  const row = [];
  const marker = {};
  row[3] = marker;
  matrix.template = { invalid: 1n };
  assert.equal(matrix.findRowCell(row, point, true), marker);
  row[3] = false;
  assert.throws(() => matrix.findRowCell(row, point, true), TypeError);
  assert.equal(row[3], false);
  Object.defineProperty(row, 3, { get: () => assert.fail('read before validating') });
  assert.throws(() => matrix.findRowCell(row, { ...point, address: 'D2' }, false), RangeError);
  assert.deepEqual(book.definedNames.model, []);
});

test('caller-owned rows keep address identity and never create workbook names', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Points');
  const row = [];
  const point = { row: '2', col: '3', address: 'C2', $col$row: '$C$2' };
  assert.equal(matrix.findRowCell(row, point, false), undefined);
  assert.equal(matrix.findRowCell(row, point, true), point);
  assert.equal(row[3], point);
  assert.equal(matrix.findRowCell(row, { ...point }, true), point);
  assert.equal(matrix.findRowCell(row, 'Data!D2', true).address, 'D2');
  assert.equal(matrix.findCell('Data!C2'), undefined);
  assert.deepEqual(book.definedNames.model, []);
  assert.equal(sheet.rowCount, 0);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.model, []);
});

test('live matrix rows resolve decimal address strings against the owning row only', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  book.addWorksheet('Other');
  const matrix = book.definedNames.getMatrix('Points');
  const p = { sheetName: 'Data', row: 2, col: 3 };
  const row = matrix.findSheetRow(matrix.findSheet(p, true), p, true);
  const address = { row: '2', col: '3', address: 'C2', $col$row: '$C$2' };
  const result = matrix.findRowCell(row, address, true);
  assert.equal(result.col, 3);
  assert.equal(result.sheetName, 'Data');
  assert.deepEqual(matrix.findCell('Data!C2'), result);
  assert.throws(
    () => matrix.findRowCell(row, { ...address, sheetName: 'Other' }, true),
    RangeError,
  );
  assert.throws(() => matrix.findRowCell(row, { ...address, row: '4' }, true), RangeError);
  assert.equal(matrix.findCell('Other!C2'), undefined);
  assert.deepEqual(book.definedNames.model, [{ name: 'Points', ranges: ['Data!$C$2'] }]);
});

test('plain matrix row creation validates bounds and copies templates before assignment', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Points');
  const p = { sheetName: 'Data', row: 2, col: 3 };
  const plain = [];
  for (const col of ['0', '16385', '2.5', '3x', '-1', 'length', '__proto__', null])
    assert.throws(() => matrix.findRowCell(plain, { ...p, col }, true), RangeError);
  assert.equal(plain.length, 0);
  assert.throws(() => matrix.findRowCell(plain, { ...p, address: 'D2' }, true), RangeError);
  matrix.template = { tag: { items: [1] }, col: 99 };
  const cell = matrix.findRowCell(plain, p, true);
  cell.tag.items.push(2);
  assert.equal(cell.col, 3);
  assert.deepEqual(matrix.template.tag.items, [1]);
  matrix.template = { bad: 1n };
  assert.throws(() => matrix.findRowCell(plain, { ...p, col: 4 }, true), TypeError);
  assert.equal(plain.length, 4);
  assert.deepEqual(book.definedNames.model, []);
});

test('caller-owned matrix grids locate sparse rows without a workbook sheet', () => {
  const book = new Workbook();
  const matrix = book.definedNames.getMatrix('Points');
  const grid = [];
  assert.equal(matrix.findSheetRow(grid, { row: 4 }, false), undefined);
  assert.equal(grid.length, 0);
  const row = matrix.findSheetRow(grid, { row: '4' }, true);
  assert.equal(grid.length, 5);
  assert.deepEqual(Object.keys(grid), ['4']);
  assert.equal(row, grid[4]);
  const address = { row: '4', col: '2', address: 'B4', $col$row: '$B$4' };
  assert.equal(matrix.findSheetRow(grid, address, true), row);
  assert.equal(matrix.findRowCell(row, address, true), address);
  assert.equal(matrix.findSheetRow(grid, { ...address, sheetName: 'NotInWorkbook' }), row);
  assert.equal(grid[4][2], address);
  assert.deepEqual(Object.keys(matrix.sheets), []);
  assert.deepEqual(book.definedNames.model, []);
  assert.equal(book.worksheets.length, 0);
});

test('matrix grid row lookup validates coordinates before reading or creating an array slot', () => {
  const matrix = new Workbook().definedNames.getMatrix('Points');
  const grid = [];
  for (const row of [0, -1, 0.5, 1048577, '03', ' 2', '2.0', '2x', 'length', '__proto__', null]) {
    assert.throws(() => matrix.findSheetRow(grid, { row }, true), RangeError);
    assert.throws(() => matrix.findSheetRow(grid, { row }, false), RangeError);
  }
  for (const extra of [
    { col: 0 },
    { col: '16385' },
    { col: 2, address: 'B1' },
    { col: 1, $col$row: '$B$2' },
  ])
    assert.throws(() => matrix.findSheetRow(grid, { row: 2, ...extra }, true), RangeError);
  assert.equal(grid.length, 0);
  assert.throws(() => matrix.findSheetRow(grid, 'Missing!A1', true), RangeError);
  assert.equal(matrix.findSheetRow(grid, { row: '1048576' }, true), grid[1048576]);
});

test('row-only matrix lookups use the owning live sheet and reject foreign views', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  book.addWorksheet('Other');
  const matrix = book.definedNames.getMatrix('Points');
  const grid = matrix.findSheet('Data!A1', true);
  const row = matrix.findSheetRow(grid, { row: '2' }, true);
  assert.equal(matrix.findSheetRow(grid, 'Data!B2'), row);
  const address = { row: '2', col: '1', address: 'A2', $col$row: '$A$2' };
  assert.equal(matrix.findSheetRow(grid, address), row);
  assert.throws(() => matrix.findSheetRow(grid, { row: 3, sheetName: 'Other' }, true), RangeError);
  assert.throws(() => matrix.findSheetRow(row, { row: 3 }, true), RangeError);
  assert.throws(
    () => book.definedNames.getMatrix('OtherPoints').findSheetRow(grid, { row: 3 }, true),
    RangeError,
  );
  assert.equal(grid.length, 3);
  matrix.findRowCell(row, address, true);
  assert.equal(matrix.findCell('Data!A2').address, 'A2');
  assert.equal(sheet.rowCount, 0);
});

test('sheet lookups accept a sheet name, a qualified rectangle or a decimal point without allocating cells', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Local');
  const inputs = [
    { sheetName: 'Data' },
    { sheetName: 'data', top: 1, left: 1, bottom: 1048576, right: 16384 },
    { sheetName: 'Data', row: '2', col: '1', address: 'A2', $col$row: '$A$2' },
    'Data!B1',
  ];
  for (const input of inputs) assert.equal(matrix.findSheet(input), undefined);
  assert.deepEqual(Object.keys(matrix.sheets), []);
  const grid = matrix.findSheet(inputs[0], true);
  assert.equal(grid, matrix.sheets.Data);
  for (const input of inputs) assert.equal(matrix.findSheet(input, true), grid);
  assert.equal(grid.length, 0);
  assert.deepEqual(names.model, []);
  matrix.addCell('Data!B2');
  sheet.name = 'Revised';
  assert.equal(matrix.findSheet({ sheetName: 'Revised' }), grid);
  assert.equal(grid[2][2].sheetName, 'Revised');
  assert.equal(sheet.rowCount, 0);
  book.removeWorksheet(sheet.id);
  book.addWorksheet('Revised');
  assert.equal(matrix.findSheet({ sheetName: 'Revised' }), undefined);
  assert.notEqual(matrix.findSheet({ sheetName: 'Revised' }, true), grid);
});

test('sheet lookup validates supplied coordinates and the worksheet before registration', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Local');
  for (const fields of [
    { sheetName: 'Other' },
    { sheetName: undefined },
    { row: '1' },
    { col: 2 },
    { address: 'A1' },
    { row: 1, col: 1, address: 'B2' },
    { row: 1, col: 1, $col$row: '$A$2' },
    { row: 1, col: '02' },
    { row: '1048577', col: 2 },
    { row: 1, col: 16385 },
    { right: 2 },
    { top: 1, left: 1, bottom: 2 },
    { top: 2, left: 1, bottom: 1, right: 1 },
  ]) {
    assert.throws(() => matrix.findSheet({ sheetName: 'Data', ...fields }, true), RangeError);
  }
  assert.throws(() => matrix.findSheet({ top: 1, left: 1, bottom: 3, right: 3 }, true), RangeError);
  assert.throws(() => matrix.getCellEx('Data!A1:B2'), RangeError);
  assert.deepEqual(Object.keys(matrix.sheets), []);
});

test('sheet-qualified decimal addresses support point and name operations with numeric results', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Local');
  const point = Object.freeze({
    sheetName: 'Data',
    row: '2',
    col: '1',
    address: 'A2',
    $col$row: '$A$2',
  });
  const normalized = { ...point, row: 2, col: 1 };
  assert.equal(matrix.findCellEx(point), undefined);
  assert.deepEqual(matrix.getCellEx(point), normalized);
  assert.deepEqual(matrix.findCellEx(point), normalized);
  matrix.removeCellEx(point);
  assert.equal(matrix.findCellEx(point), undefined);
  matrix.addCellEx(point);
  names.addEx(point, 'Other');
  assert.deepEqual(names.getNamesEx(point), ['Local', 'Other']);
  names.removeEx(point, 'Local');
  assert.deepEqual(names.getNamesEx(point), ['Other']);
  assert.deepEqual(matrix.findCellEx(point, true), normalized);
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(loaded.definedNames.getNamesEx(point), ['Local', 'Other']);
  names.removeAllNames(point);
  assert.deepEqual(names.model, []);
  assert.equal(sheet.rowCount, 0);
});

test('malformed point records cannot add or remove named cells', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Local');
  matrix.addCell('Data!A2');
  const before = names.model;
  for (const fields of [
    { row: '2e0' },
    { col: '01' },
    { col: '16385' },
    { row: '0' },
    { address: 'B2' },
    { $col$row: '$A$1' },
    { sheetName: 'Other' },
  ]) {
    const point = { sheetName: 'Data', row: 2, col: 1, ...fields };
    assert.throws(() => names.addEx(point, 'Other'), RangeError);
    assert.throws(() => matrix.findCellEx(point, true), RangeError);
    assert.throws(() => names.removeAllNames(point), RangeError);
    assert.throws(() => matrix.removeCellEx(point), RangeError);
    assert.deepEqual(names.model, before);
  }
});

test('removing all names captures a changing coordinate only once', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  names.add('Data!A2:A3', 'First');
  names.add('Data!A2:A3', 'Second');
  let reads = 0;
  names.removeAllNames({
    sheetName: 'Data',
    get row() {
      return ++reads === 1 ? '2' : '3';
    },
    col: '1',
  });
  assert.equal(reads, 1);
  assert.deepEqual(names.getNames('Data!A2'), []);
  assert.deepEqual(names.getNames('Data!A3'), ['First', 'Second']);
});

test('named rectangles snapshot templates only for new points and preserve earlier edits', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Grid');
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  matrix.getCellAt('Grid', 1, 1);
  matrix.template = { data: { labels: ['seed'] } };
  const earlier = matrix.getCell('Grid!B1');
  earlier.data.labels.push('edit');
  names.add('Grid!A1:C2', 'Area');
  matrix.template.data.labels[0] = 'later';
  names.addEx({ sheetName: 'Grid', top: 2, left: 2, bottom: 3, right: 4 }, 'Area');
  matrix.template = undefined;
  assert.equal(matrix.findCell('Grid!A1').data, undefined);
  assert.equal(matrix.findCell('Grid!B1'), earlier);
  assert.deepEqual(earlier.data.labels, ['seed', 'edit']);
  const c = matrix.findCell('Grid!C2');
  c.data.labels.push('only C2');
  assert.equal(matrix.sheets.Grid[2][3], c);
  assert.deepEqual(matrix.findCell('Grid!B2').data.labels, ['seed']);
  assert.deepEqual(matrix.findCell('Grid!D2').data.labels, ['later']);
  assert.deepEqual(matrix.findCell('Grid!B3').data.labels, ['later']);
  assert.equal(sheet.rowCount, 0);
});

test('template rectangles move and split with cached and unread points', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  matrix.template = { tag: 'old' };
  names.add('Data!A1:D4', 'Area');
  const held = matrix.findCell('Data!B3');
  held.tag = 'edited';
  names.remove('Data!C2:C3', 'Area');
  matrix.template = { tag: 'new' };
  matrix.getCellAt('Data', 2, 3);
  assert.equal(matrix.findCell('Data!C2').tag, undefined);
  names.add('Data!C3:C3', 'Area');
  matrix.spliceRows('Data', 2, 0, 1);
  names.spliceColumns('Data', 1, 0, 1);
  assert.equal(matrix.findCell('Data!C4'), held);
  assert.equal(held.address, 'C4');
  assert.equal(held.tag, 'edited');
  assert.equal(matrix.findCell('Data!B2'), undefined);
  assert.equal(matrix.findCell('Data!D3').tag, undefined);
  assert.equal(matrix.findCell('Data!D4').tag, 'new');
  assert.equal(matrix.findCell('Data!E5').tag, 'old');
  sheet.name = 'Moved';
  names.spliceRows('Moved', 1, 2, 0);
  assert.equal(matrix.findCell('Moved!C2'), held);
  assert.equal(matrix.findCell('Moved!E1').tag, 'old');
  assert.equal(sheet.rowCount, 0);
});

test('failed rectangle snapshots leave memberships and earlier templates intact', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  matrix.template = { tag: 'seed' };
  names.add('Data!A1:B2', 'Area');
  const before = names.model;
  matrix.template = { bad: 1n };
  names.add('Data!A1:B2', 'Area');
  assert.throws(() => names.add('Data!B2:C3', 'Area'), TypeError);
  assert.deepEqual(names.model, before);
  assert.equal(matrix.findCell('Data!A2').tag, 'seed');
  matrix.addCellEx({ sheetName: 'Data', top: 5, bottom: 6, left: 1, right: 2 });
  assert.equal(matrix.findCell('Data!A5').tag, undefined);
});

test('whole-sheet named templates stay sparse through access, deletion and replacement', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  let copies = 0;
  matrix.template = {
    get tag() {
      copies++;
      return { label: 'initial' };
    },
  };
  names.add('Data!A1:XFD1048576', 'Area');
  assert.equal(copies, 1);
  matrix.template = undefined;
  const last = matrix.findCell('Data!XFD1048576');
  last.tag.label = 'last';
  assert.throws(() => matrix.spliceRows('Data', 1, 0, 1), RangeError);
  assert.equal(matrix.findCell('Data!XFD1048576'), last);
  names.remove('Data!C1:XFD1048575', 'Area');
  assert.equal(matrix.findCell('Data!A500000').tag.label, 'initial');
  assert.equal(matrix.getCellAt('Data', 500000, 5).tag, undefined);
  assert.equal(copies, 1);
  assert.equal(sheet.rowCount, 0);
  names.model = [{ name: 'Area', ranges: ['Data!A1'] }];
  assert.equal(matrix.findCell('Data!A3').tag.label, 'initial');
  assert.equal(names.getMatrix('Area').findCell('Data!A1').tag, undefined);
});

test('popping a name grid returns the removed sparse row independently of the live view', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Chosen');
  matrix.template = { data: { tags: [] } };
  matrix.addCell('Data!B2:B3');
  matrix.addCell('Data!F3');
  book.definedNames.add('Data!F3', 'Other');
  const grid = matrix.sheets.Data;
  const held = grid[3];
  held.length = 10;
  held[6].data.tags.push('original');
  const popped = grid.pop();
  assert.equal(popped.length, 10);
  assert.deepEqual(Object.keys(popped), ['2', '6']);
  assert.equal(popped[2].address, 'B3');
  assert.deepEqual(popped[6].data.tags, ['original']);
  assert.equal(held[6], undefined);
  assert.equal(grid.length, 3);
  assert.equal(matrix.findCell('Data!B3'), undefined);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    copy.definedNames.getMatrix('Chosen').map((c) => c.address),
    ['B2'],
  );
  assert.equal(copy.definedNames.getMatrix('Other').findCell('Data!F3').address, 'F3');
  matrix.addCell('Data!F3');
  popped[6].data.tags.push('detached');
  assert.deepEqual(held[6].data.tags, []);
  assert.equal(sheet.rowCount, 0);
});

test('grid pop distinguishes empty rows and holes and supports borrowed calls', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Chosen');
  const grid = matrix.findSheet('Data!B2', true);
  assert.equal(grid.pop(), undefined);
  assert.equal(grid.length, 0);
  matrix.findSheetRow(grid, 'Data!A2', true).length = 6;
  grid.length = 4;
  assert.equal(grid.pop(), undefined);
  assert.equal(grid.length, 3);
  const empty = grid.pop();
  assert.equal(empty.length, 6);
  assert.deepEqual(Object.keys(empty), []);
  const other = book.definedNames.getMatrix('Second');
  other.addCell('Data!D4');
  const pop = grid.pop;
  assert.equal(pop.call(other.sheets.Data)[4].address, 'D4');
  assert.equal(other.findCell('Data!D4'), undefined);
  const plain = [1, 2, 3];
  assert.equal(pop.call(plain), 3);
  assert.deepEqual(plain, [1, 2]);
  assert.equal(grid.pop(), undefined);
  assert.equal(grid.pop(), undefined);
  assert.equal(grid.length, 0);
});

test('popping the last Excel row of a whole-column name only materializes that row', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Wide');
  matrix.addCell('Data!B1:B1048576');
  matrix.addCell('Data!XFD1048576');
  const grid = matrix.sheets.Data;
  const end = grid.pop();
  assert.equal(end.length, 16385);
  assert.deepEqual(Object.keys(end), ['2', '16384']);
  assert.equal(end[16384].address, 'XFD1048576');
  assert.equal(grid.length, 1048576);
  assert.equal(matrix.findCell('Data!B1048576'), undefined);
  assert.equal(grid[1048575][2].address, 'B1048575');
  assert.equal(sheet.rowCount, 0);
});

test('popping the reserved zero slot of a matrix row returns undefined', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Chosen');
  m.addCell('Data!A1');
  const row = m.sheets.Data[1];
  assert.equal(row.pop().address, 'A1');
  assert.equal(row.length, 1);
  assert.equal(row.pop(), undefined);
  assert.equal(row.length, 0);
  assert.equal(row.pop(), undefined);
  assert.equal(m.findCell('Data!A1'), undefined);
});

test('a grid tail splice preserves sparse widths, template edits and prior row handles', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Coverage');
  m.template = { labels: [] };
  for (const cell of ['B2', 'D4', 'F4', 'C6']) m.addCell('Data!' + cell);
  book.definedNames.add('Data!C6', 'Keep');
  const grid = m.sheets.Data,
    held = grid[4];
  held[6].labels.push('old');
  held.length = 10;
  const removed = grid.splice(-3);
  assert.equal(removed.length, 3);
  assert.deepEqual(Object.keys(removed), ['0', '2']);
  assert.equal(removed[0].length, 10);
  assert.deepEqual(Object.keys(removed[0]), ['4', '6']);
  assert.deepEqual(removed[0][6].labels, ['old']);
  assert.equal(removed[2][3].address, 'C6');
  assert.equal(grid.length, 4);
  assert.equal(held[6], undefined);
  assert.deepEqual(
    m.map((c) => c.address),
    ['B2'],
  );
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    saved.definedNames.getMatrix('Coverage').map((c) => c.address),
    ['B2'],
  );
  assert.equal(saved.definedNames.getMatrix('Keep').findCell('Data!C6').address, 'C6');
  m.addCell('Data!F4');
  removed[0][6].labels.push('detached');
  assert.deepEqual(held[6].labels, []);
  assert.equal(sheet.rowCount, 0);
});

test('tail splice follows array argument rules and preserves empty rows', () => {
  for (const args of [[2], [2, 3], [-3, 99], [2.9, Infinity]]) {
    const book = new Workbook();
    book.addWorksheet('Data');
    const m = book.definedNames.getMatrix('Coverage');
    m.addCell('Data!A1:A2');
    const grid = m.sheets.Data;
    m.findSheetRow(grid, 'Data!A4', true).length = 6;
    for (const noop of [[], [2, undefined], [2, -1], [2, NaN], [5], [10, 9]]) {
      assert.deepEqual(grid.splice(...noop), []);
      assert.equal(grid.length, 5);
    }
    const result = grid.splice(...args);
    assert.deepEqual(Object.keys(result), ['0', '2']);
    assert.equal(result[0][1].address, 'A2');
    assert.equal(result[2].length, 6);
    assert.deepEqual(Object.keys(result[2]), []);
    assert.equal(grid.length, 2);
    const all = grid.splice(-Infinity);
    assert.equal(all.length, 2);
    assert.equal(0 in all, false);
    assert.equal(all[1][1].address, 'A1');
    assert.equal(grid.length, 0);
  }
});

test('tail splice snapshots just the last rows and works with borrowed receivers', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Tall');
  matrix.addCell('Data!B1:B1048576');
  const grid = matrix.sheets.Data;
  const splice = grid.splice;
  const result = grid.splice(-2);
  assert.deepEqual(
    result.map((row) => row[2].address),
    ['B1048575', 'B1048576'],
  );
  assert.equal(grid.length, 1048575);
  assert.equal(grid[1048574][2].address, 'B1048574');
  const other = book.definedNames.getMatrix('Other');
  other.addCell('Data!B2:C3');
  const rows = other.sheets.Data;
  assert.equal(splice.call(rows, 3)[0][3].address, 'C3');
  const points = splice.call(rows[2], 0, 999);
  assert.deepEqual(Object.keys(points), ['2', '3']);
  assert.equal(points[3].address, 'C2');
  assert.equal(rows[2].length, 0);
  assert.equal(sheet.rowCount, 0);
  const array = [1, 2, 3];
  assert.deepEqual(splice.call(array, 1, 1, 5), [2]);
  assert.deepEqual(array, [1, 5, 3]);
});

function replacementRow(row, col, width = col + 1) {
  const values = new Array(width);
  values[col] = { sheetName: 'Data', row, col };
  return values;
}

test('replacing grid rows snapshots the removed records and preserves unaffected views', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  book.addWorksheet('Other');
  const m = book.definedNames.getMatrix('Coverage');
  m.template = { tags: [] };
  for (const item of ['Data!B2', 'Data!D4', 'Data!F4', 'Data!C6', 'Other!A4']) m.addCell(item);
  book.definedNames.add('Data!D4', 'Keep');
  const grid = m.sheets.Data;
  const held = grid[4];
  held.length = 12;
  held[6].tags.push('old');
  const replacement = replacementRow(4, 1, 9);
  const removed = grid.splice(-3, 2, replacement, replacementRow(5, 2));
  assert.equal(removed.length, 2);
  assert.deepEqual(Object.keys(removed), ['0']);
  assert.equal(removed[0].length, 12);
  assert.deepEqual(Object.keys(removed[0]), ['4', '6']);
  assert.deepEqual(removed[0][6].tags, ['old']);
  assert.equal(held[6], undefined);
  assert.equal(held[1].address, 'A4');
  assert.equal(grid[4].length, 9);
  replacement.length = 0;
  assert.equal(grid.length, 7);
  assert.equal(grid[5][2].address, 'B5');
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    copy.definedNames
      .getMatrix('Coverage')
      .map((c) => c.sheetName + '!' + c.address)
      .sort(),
    ['Data!A4', 'Data!B2', 'Data!B5', 'Data!C6', 'Other!A4'],
  );
  assert.equal(copy.definedNames.getMatrix('Keep').findCell('Data!D4').address, 'D4');
  assert.equal(sheet.rowCount, 0);
});

test('all replacement rows validate before a grid splice changes any name', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Chosen');
  m.addCell('Data!B2:C4');
  const grid = m.sheets.Data;
  const prior = book.definedNames.model;
  for (const invalid of [null, {}, replacementRow(4, 1), new Array(16386)]) {
    assert.throws(() => grid.splice(2, 2, replacementRow(2, 1), invalid), RangeError);
    assert.deepEqual(book.definedNames.model, prior);
    assert.equal(grid[2].length, 4);
  }
  const row = grid[2];
  const result = grid.splice(2, 1, row);
  assert.deepEqual(Object.keys(result[0]), ['2', '3']);
  delete row[2];
  assert.equal(result[0][2].address, 'B2');
});

test('a replacement spanning the final old entry preserves name flags and reads each input once', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  book.definedNames.model = [
    { name: 'Chosen', ranges: ['Data!$A$2'], hidden: true, comment: 'keep' },
  ];
  const grid = book.definedNames.getMatrix('Chosen').sheets.Data;
  grid.length = 4;
  const next = [];
  let reads = 0;
  Object.defineProperty(next, 2, {
    get() {
      reads++;
      return { sheetName: 'Data', row: 3, col: 2 };
    },
  });
  const removed = grid.splice(2, 100, [], next);
  assert.equal(reads, 1);
  assert.equal(removed[0][1].address, 'A2');
  assert.equal(1 in removed, false);
  assert.equal(grid[2].length, 0);
  assert.deepEqual(book.definedNames.model, [
    { name: 'Chosen', ranges: ['Data!$B$3'], hidden: true, comment: 'keep' },
  ]);
});

test('grid replacement near the last row retains sparse coverage and works when borrowed', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Chosen');
  m.addCell('Data!A1:A1048576');
  const grid = m.sheets.Data;
  const splice = grid.splice;
  const last = splice.call(grid, 1048576, 1, replacementRow(1048576, 3));
  assert.equal(last[0][1].address, 'A1048576');
  assert.equal(grid[1048576][3].address, 'C1048576');
  assert.equal(grid[1048575][1].address, 'A1048575');
  assert.equal(grid.length, 1048577);
});

test('middle grid removal shifts sparse rows and live metadata for just one sheet and name', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  book.addWorksheet('Other');
  const matrix = book.definedNames.getMatrix('Coverage');
  matrix.template = { tags: [] };
  for (const point of ['Data!B2', 'Data!D4', 'Data!F4', 'Data!C6', 'Other!C6'])
    matrix.addCell(point);
  book.definedNames.add('Data!C6', 'Keep');
  const grid = matrix.sheets.Data;
  const point = grid[6][3];
  point.tags.push(6);
  grid[6].length = 11;
  const removed = grid.splice(4, 1);
  assert.deepEqual(Object.keys(removed[0]), ['4', '6']);
  assert.equal(grid.length, 6);
  assert.equal(grid[5].length, 11);
  assert.equal(grid[5][3], point);
  assert.equal(point.address, 'C5');
  assert.equal(grid[6], undefined);
  assert.equal(matrix.sheets.Other[6][3].address, 'C6');
  assert.equal(sheet.rowCount, 0);
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(saved.definedNames.getMatrix('Coverage').findCell('Data!C5').address, 'C5');
  assert.deepEqual(saved.definedNames.getNames('Data!C6'), ['Keep']);
});

test('grid growth and mixed replacement use destination coordinates and preserve flags', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  book.definedNames.model = [
    { name: 'Coverage', ranges: ['Data!$C$3'], hidden: true, comment: 'stay' },
  ];
  const m = book.definedNames.getMatrix('Coverage');
  const grid = m.sheets.Data;
  grid.length = 6;
  assert.deepEqual(grid.splice(2, 0, replacementRow(2, 1), []), []);
  assert.equal(grid.length, 8);
  assert.equal(grid[3].length, 0);
  assert.equal(grid[5][3].address, 'C5');
  const old = grid.splice(2, 4, replacementRow(2, 4));
  assert.deepEqual(Object.keys(old), ['0', '1', '3']);
  assert.equal(old[3][3].address, 'C5');
  assert.equal(grid.length, 5);
  assert.deepEqual(book.definedNames.model, [
    { name: 'Coverage', ranges: ['Data!$D$2'], hidden: true, comment: 'stay' },
  ]);
  const live = grid[2];
  grid.splice(2, 0, live);
  assert.equal(grid[2][4].address, 'D2');
  assert.equal(grid[3][4].address, 'D3');
});

test('grid shifts reject invalid edits before touching surviving names or sparse row widths', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Coverage');
  m.addCell('Data!B2:D3');
  const grid = m.sheets.Data;
  const before = book.definedNames.model;
  for (const edit of [
    () => grid.splice(2, 1, replacementRow(2, 4), replacementRow(4, 4)),
    () => grid.splice(0, 1),
    () => grid.splice(2, 0, {}),
  ]) {
    assert.throws(edit, RangeError);
    assert.deepEqual(book.definedNames.model, before);
    assert.equal(grid.length, 4);
  }
  grid.length = 1048577;
  assert.throws(() => grid.splice(1, 0, []), RangeError);
  assert.equal(grid.length, 1048577);
  assert.deepEqual(book.definedNames.model, before);
  book.removeWorksheet(sheet.id);
  book.addWorksheet('Data');
  m.addCell('Data!A2');
  assert.throws(() => grid.splice(1, 0, []), RangeError);
  assert.equal(m.findCell('Data!A2').address, 'A2');
});

test('named grid deletion shifts a whole column without allocating worksheet rows', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Whole');
  m.addCell('Data!B1:B1048576');
  const grid = m.sheets.Data;
  const removed = grid.splice(2, 2);
  assert.deepEqual(
    removed.map((row) => row[2].address),
    ['B2', 'B3'],
  );
  assert.equal(grid.length, 1048575);
  assert.equal(grid[1048574][2].address, 'B1048574');
  assert.equal(grid[1048575], undefined);
  assert.equal(sheet.rowCount, 0);
});

test('successive grid splices agree with sparse arrays for occupied rows, holes and widths', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Edited');
  const grid = m.findSheet('Data!A1', true);
  grid.length = 8;
  const expected = new Array(8);
  let seed = 483;
  const random = (n) => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return seed % n;
  };
  const describe = (rows) => rows.map((row) => [row.length, Object.keys(row)]);
  for (let i = 0; i < 200; i++) {
    const start = 1 + random(expected.length);
    const remove = random(4);
    const insert = Array.from({ length: random(4) }, (_, index) => {
      const col = 1 + random(7);
      return random(5) === 0 ? [] : replacementRow(start + index, col, col + 1 + random(3));
    });
    const before = expected.splice(start, remove, ...insert);
    const removed = grid.splice(start, remove, ...insert);
    assert.deepEqual(describe(removed), describe(before));
    assert.deepEqual(describe(grid), describe(expected));
    expected.forEach((row, r) =>
      row.forEach((_, col) => {
        assert.equal(grid[r][col].row, r);
        assert.equal(grid[r][col].col, col);
      }),
    );
  }
});

test('single row splice moves only the selected points, including live and lazy metadata', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  book.addWorksheet('Other');
  const m = book.definedNames.getMatrix('Coverage');
  m.template = { tags: [] };
  book.definedNames.add('Data!D1:G3', 'Coverage');
  book.definedNames.add('Other!F2', 'Coverage');
  book.definedNames.add('Data!F2', 'Keep');
  const grid = m.sheets.Data,
    row = grid[2],
    held = row[6];
  held.tags.push('held');
  const removed = row.splice(4, 1);
  assert.equal(removed[0].address, 'D2');
  assert.equal(row.length, 7);
  assert.equal(grid[2][5], held);
  assert.equal(held.address, 'E2');
  assert.equal(held.$col$row, '$E$2');
  assert.deepEqual(held.tags, ['held']);
  assert.deepEqual(row[6].tags, []);
  assert.equal(grid[1][7].address, 'G1');
  assert.equal(grid[3][7].address, 'G3');
  assert.equal(m.sheets.Other[2][6].address, 'F2');
  assert.equal(sheet.rowCount, 0);
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(saved.definedNames.getNames('Data!G2'), []);
  assert.deepEqual(saved.definedNames.getNames('Data!F2').sort(), ['Coverage', 'Keep']);
});

test('single row splice supports sparse insertion and replacement with name flags', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  book.definedNames.model = [
    { name: 'Coverage', ranges: ['Data!$D$2'], hidden: true, comment: 'keep' },
  ];
  const m = book.definedNames.getMatrix('Coverage');
  const row = m.sheets.Data[2];
  row.length = 9;
  const point = (col) => ({ sheetName: 'Data', row: 2, col });
  assert.deepEqual(row.splice(3, 0, point(3), undefined), []);
  assert.equal(row.length, 11);
  assert.deepEqual(Object.keys(row), ['3', '6']);
  const old = row.splice(-8, 4, point(3));
  assert.equal(old.length, 4);
  assert.deepEqual(Object.keys(old), ['0', '3']);
  assert.equal(old[3].address, 'F2');
  assert.equal(row.length, 8);
  assert.deepEqual(book.definedNames.model, [
    { name: 'Coverage', ranges: ['Data!$C$2'], hidden: true, comment: 'keep' },
  ]);
});

test('single row splice rejects invalid batches, stale sheets and column overflow before editing', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Coverage');
  for (const ref of ['B2', 'D2', 'F2']) m.addCell('Data!' + ref);
  const row = m.sheets.Data[2];
  const before = book.definedNames.model;
  for (const action of [
    () => row.splice(4, 2, undefined, { sheetName: 'Data', row: 3, col: 5 }),
    () => row.splice(0, 1),
    () => row.splice(4, 1, null),
  ]) {
    assert.throws(action, RangeError);
    assert.deepEqual(book.definedNames.model, before);
    assert.equal(row.length, 7);
  }
  const cycle = {};
  cycle.self = cycle;
  m.template = cycle;
  assert.throws(
    () => row.splice(4, 2, undefined, { sheetName: 'Data', row: 2, col: 5 }),
    TypeError,
  );
  assert.deepEqual(book.definedNames.model, before);
  m.template = undefined;
  row.length = 16385;
  assert.throws(() => row.splice(5, 0, undefined), RangeError);
  assert.equal(row.length, 16385);
  assert.deepEqual(book.definedNames.model, before);
  book.removeWorksheet(sheet.id);
  book.addWorksheet('Data');
  m.addCell('Data!B2');
  assert.throws(() => row.splice(1, 0, undefined), RangeError);
  assert.equal(m.findCell('Data!B2').address, 'B2');
});

test('single row splice splits full-height names without materializing rows', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Tall');
  m.addCell('Data!XFD1:XFD1048576');
  const mid = m.sheets.Data[500000];
  mid.splice(5, 1);
  assert.equal(mid[16383].address, 'XFC500000');
  assert.equal(m.sheets.Data[500001][16384].address, 'XFD500001');
  assert.equal(sheet.rowCount, 0);
});

test('batch push initializes one-based sparse grids and rows without allocating sheet cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Chosen');
  const grid = m.findSheet({ sheetName: 'Data' }, true);
  const first = replacementRow(1, 2);
  assert.equal(grid.push(), 0);
  assert.throws(() => grid.push(first), RangeError);
  assert.equal(grid.push(undefined, first, [], undefined), 4);
  first.length = 0;
  assert.deepEqual(Object.keys(grid), ['1', '2']);
  assert.equal(grid[1][2].address, 'B1');
  const row = grid[2];
  const push = grid.push;
  assert.equal(
    push.call(row, undefined, { sheetName: 'Data', row: 2, col: 1 }, undefined, {
      sheetName: 'Data',
      row: 2,
      col: 3,
    }),
    4,
  );
  assert.equal(0 in row, false);
  assert.deepEqual(Object.keys(row), ['1', '3']);
  assert.equal(row.push(undefined), 5);
  assert.equal(push.call(grid, replacementRow(4, 5), []), 6);
  const array = [];
  assert.equal(push.call(array, 1, 2), 2);
  assert.deepEqual(array, [1, 2]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    copy.definedNames.getMatrix('Chosen').map((c) => c.address),
    ['B1', 'A2', 'C2', 'E4'],
  );
  assert.equal(sheet.rowCount, 0);
});

test('invalid or throwing batch inputs leave names, template data and lengths unchanged', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  book.definedNames.model = [
    { name: 'Chosen', ranges: ['Data!$B$2'], hidden: true, comment: 'keep' },
  ];
  const m = book.definedNames.getMatrix('Chosen');
  const grid = m.sheets.Data,
    row = grid[2];
  const before = book.definedNames.model;
  const next = { sheetName: 'Data', row: 2, col: 3 };
  const error = new Error('Unreadable row');
  const broken = [];
  Object.defineProperty(broken, 1, {
    get() {
      throw error;
    },
  });
  assert.throws(() => row.push(next, next), RangeError);
  assert.throws(() => grid.push(replacementRow(3, 1), broken), error);
  assert.throws(() => grid.push(replacementRow(3, 1), replacementRow(8, 2)), RangeError);
  assert.equal(grid.length, 3);
  assert.equal(row.length, 3);
  assert.equal(row[3], undefined);
  assert.deepEqual(book.definedNames.model, before);
  let calls = 0;
  m.template = {
    get tag() {
      if (++calls === 2) throw error;
      return 1;
    },
  };
  assert.throws(() => row.push(next, { ...next, col: 4 }), error);
  assert.equal(row.length, 3);
  assert.deepEqual(book.definedNames.model, before);
  m.template = { tag: 'added' };
  assert.equal(row.push(next), 4);
  assert.equal(row[3].tag, 'added');
  assert.equal(book.definedNames.model[0].comment, 'keep');
  assert.equal(book.definedNames.model[0].hidden, true);
  book.removeWorksheet(sheet.id);
  book.addWorksheet('Data');
  assert.throws(() => row.push(undefined), RangeError);
  assert.throws(() => grid.push(undefined), RangeError);
  assert.throws(() => row.push(undefined, next), RangeError);
  assert.throws(() => grid.push(undefined, replacementRow(1, 1)), RangeError);
  assert.deepEqual(book.definedNames.model, []);
});

test('batch push validates the last coordinate before adding any row or address', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const m = book.definedNames.getMatrix('Last');
  const grid = m.findSheet({ sheetName: 'Data' }, true);
  grid.length = 1048576;
  const last = replacementRow(1048576, 1);
  assert.throws(() => grid.push(last, undefined), RangeError);
  assert.equal(grid.length, 1048576);
  assert.equal(grid.push(last), 1048577);
  const row = grid[1048576];
  row.length = 16384;
  const point = { sheetName: 'Data', row: 1048576, col: 16384 };
  assert.throws(() => row.push(point, undefined), RangeError);
  assert.equal(row.length, 16384);
  assert.equal(row.push(point), 16385);
  assert.deepEqual(
    m.map((c) => c.address),
    ['A1048576', 'XFD1048576'],
  );
  assert.equal(sheet.rowCount, 0);
});

test('an append reads each supplied address field once before installing it', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const grid = book.definedNames.getMatrix('Chosen').findSheet('Data!A1', true);
  const seen = [];
  const point = {};
  for (const [key, value] of Object.entries({
    sheetName: 'Data',
    row: 1,
    col: 1,
    address: 'A1',
    $col$row: '$A$1',
  })) {
    Object.defineProperty(point, key, {
      get() {
        seen.push(key);
        return value;
      },
    });
  }
  assert.equal(grid.push(undefined, []), 2);
  assert.equal(grid[1].push(undefined, point), 2);
  assert.equal(grid[1][1].address, 'A1');
  assert.deepEqual(seen, ['sheetName', 'row', 'col', 'address', '$col$row']);
});

test('fill clears named intervals without shifting addresses or losing surviving name flags', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  book.addWorksheet('Other');
  book.definedNames.model = [
    { name: 'Chosen', ranges: ['Data!$B$2:$F$4', 'Other!$B$2'], hidden: true, comment: 'keep' },
  ];
  const matrix = book.definedNames.getMatrix('Chosen');
  const grid = matrix.sheets.Data;
  const row = matrix.findSheetRow(grid, { row: 2 });
  const fill = grid.fill;
  assert.equal(fill.call(row, undefined, -4.5, -1), row);
  assert.deepEqual(Object.keys(row), ['2', '6']);
  assert.equal(row.fill(undefined), row);
  assert.equal(row.length, 7);
  assert.deepEqual(Object.keys(row), []);
  assert.equal(grid[2], row);
  assert.equal(grid.fill(undefined, -2), grid);
  assert.equal(grid.length, 5);
  assert.deepEqual(Object.keys(grid), ['2']);
  assert.equal(grid.fill(undefined), grid);
  assert.equal(row.length, 0);
  assert.deepEqual(Object.keys(grid), []);
  assert.equal(grid.length, 5);
  assert.equal(sheet.rowCount, 0);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.model, [
    { name: 'Chosen', ranges: ['Other!$B$2'], hidden: true, comment: 'keep' },
  ]);
  matrix.sheets.Other.fill(undefined);
  assert.deepEqual(book.definedNames.model, []);
  matrix.getCell('Data!A2');
  assert.equal(row[1].address, 'A2');
  assert.equal(book.definedNames.model[0].comment, undefined);
});

test('fill clears cached and lazy template points at the worksheet limits', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Tall');
  matrix.template = { version: 1 };
  book.definedNames.add('Data!A1:XFD1048576', 'Tall');
  const grid = matrix.sheets.Data;
  const first = grid[1][1];
  const last = grid[1048576];
  last[16384].version = 3;
  grid.fill(undefined, 2, -1);
  assert.equal(grid[1][1], first);
  assert.equal(grid[500000], undefined);
  assert.equal(last[16384].version, 3);
  last.fill(undefined, -1, Infinity);
  assert.equal(last.length, 16385);
  assert.equal(last[16384], undefined);
  assert.equal(last[16383].version, 1);
  matrix.template.version = 2;
  assert.equal(matrix.getCell('Data!XFD1048576').version, 2);
  assert.equal(matrix.getCell('Data!A500000').version, 2);
  grid.fill(undefined, -Infinity);
  assert.equal(grid.length, 1048577);
  assert.deepEqual(Object.keys(grid), []);
  assert.equal(sheet.rowCount, 0);
});

test('fill validates occupied destinations before writing and can repeat sparse empty rows', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Area');
  matrix.addCell('Data!B2:D5');
  const grid = matrix.sheets.Data;
  const row = grid[2];
  const before = book.definedNames.model;
  const point = { sheetName: 'Data', row: 2, col: 1 };
  assert.throws(() => row.fill(point, 1, 3), RangeError);
  assert.throws(() => grid.fill(replacementRow(2, 1), 2, 4), RangeError);
  assert.throws(() => grid.fill(new Array(16386), 2), RangeError);
  assert.throws(() => grid.fill([], 0, 2), RangeError);
  assert.equal(grid.fill(null, NaN, 0), grid);
  assert.equal(grid.fill(null, Infinity), grid);
  assert.equal(grid.fill(null, 3, 1), grid);
  assert.throws(() => grid.fill(undefined, 1n), TypeError);
  assert.deepEqual(book.definedNames.model, before);
  assert.equal(row.fill(point, 1, 2), row);
  assert.equal(row[1].address, 'A2');
  grid.fill(replacementRow(3, 4), 3, 4);
  assert.deepEqual(Object.keys(grid[3]), ['4']);
  const sparse = new Array(12);
  grid.fill(sparse, 2, 5);
  sparse.length = 0;
  assert.equal(row.length, 12);
  assert.equal(grid[4].length, 12);
  assert.deepEqual(
    matrix.map((c) => c.address),
    ['B5', 'C5', 'D5'],
  );
  grid[3][1] = { sheetName: 'Data', row: 3, col: 1 };
  assert.equal(row[1], undefined);
  const plain = [1, 2, 3];
  assert.equal(grid.fill.call(plain, 'x', -2), plain);
  assert.deepEqual(plain, [1, 'x', 'x']);
});

test('fill resolves bounds once against the original length and checks sheet identity', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Area');
  matrix.addCell('Data!B2:F6');
  const grid = matrix.sheets.Data;
  const row = grid[2];
  const order = [];
  row.fill(
    undefined,
    {
      valueOf() {
        order.push('start');
        row.length = 3;
        return 2;
      },
    },
    {
      valueOf() {
        order.push('end');
        return -1;
      },
    },
  );
  assert.deepEqual(order, ['start', 'end']);
  assert.equal(row.length, 6);
  assert.deepEqual(Object.keys(row), []);
  grid.fill(
    [],
    {
      valueOf() {
        grid.length = 2;
        return 3;
      },
    },
    -1,
  );
  assert.equal(grid.length, 6);
  assert.deepEqual(Object.keys(grid), ['3', '4', '5']);
  assert.throws(
    () =>
      grid.fill(undefined, {
        valueOf() {
          book.removeWorksheet(sheet.id);
          book.addWorksheet('Data');
          matrix.addCell('Data!C4');
          return 1;
        },
      }),
    RangeError,
  );
  assert.equal(matrix.findCell('Data!C4').address, 'C4');
});

test('matrix copyWithin validates the entire source before clearing a single address', async () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  book.addWorksheet('Other');
  const matrix = book.definedNames.getMatrix('Budget');
  matrix.template = { detail: { amount: 0 } };
  for (const address of ['Data!A1', 'Data!D1', 'Data!D4', 'Other!A1']) matrix.addCell(address);
  const grid = matrix.sheets.Data;
  const row = grid[1];
  row[1].detail.amount = 42;
  for (const view of [grid, row]) {
    assert.throws(() => view.copyWithin(1, 3, 5), /Mismatched matrix address/);
    assert.equal(row[1].detail.amount, 42);
    assert.equal(view.copyWithin(0, 0), view);
    assert.equal(view.copyWithin(0, 2, 3), view);
    assert.throws(() => view.copyWithin(0, 1, 2), RangeError);
    assert.equal(view.length, 5);
    assert.deepEqual(Object.keys(view), ['1', '4']);
  }
  assert.equal(row.copyWithin(1, -3, -1), row);
  assert.equal(grid.copyWithin(-1, 0, 1), grid);
  assert.deepEqual(
    matrix.map((c) => c.sheetName + '!' + c.address),
    ['Data!D1', 'Other!A1'],
  );
  assert.equal(row.length, 5);
  assert.equal(grid.length, 5);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.getRanges('Budget').ranges, ['Data!$D$1', 'Other!$A$1']);
});

test('matrix copyWithin retains empty widths and holes across overlapping grid intervals', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const grid = book.definedNames.getMatrix('Band').findSheet({ sheetName: 'Data' }, true);
  grid.push(undefined, new Array(3), undefined, [], new Array(9), undefined);
  const widths = () => Array.from(grid, (r) => r?.length);
  assert.throws(() => grid.copyWithin(0, 1, 2), RangeError);
  grid.copyWithin(2, 1);
  assert.deepEqual(widths(), [undefined, 3, 3, undefined, 0, 9]);
  grid.copyWithin(1, 2, Infinity);
  assert.deepEqual(widths(), [undefined, 3, undefined, 0, 9, 9]);
  grid[1].length = 1;
  assert.equal(grid[4].length, 9);
  grid[4].length = 4;
  assert.equal(grid[5].length, 9);
  const plain = ['a', 'b', 'c'];
  assert.equal(grid.copyWithin.call(plain, 1, 0, 2), plain);
  assert.deepEqual(plain, ['a', 'a', 'b']);
});

test('matrix copyWithin normalizes bounds once and respects index zero on both levels', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Window');
  matrix.addCell('Data!C3');
  const grid = matrix.sheets.Data;
  const row = grid[3];
  for (const view of [row, grid]) {
    const seen = [];
    const offset = (n) => ({
      valueOf() {
        seen.push(n);
        return n;
      },
    });
    assert.equal(view.copyWithin(offset(-1), offset(NaN), offset(1.5)), view);
    assert.deepEqual(seen, [-1, NaN, 1.5]);
    assert.deepEqual(Object.keys(view), []);
    assert.equal(view.copyWithin(-Infinity, 0), view);
    assert.throws(() => view.copyWithin(1, 0, 2n), TypeError);
  }
});

test('matrix copyWithin copies full-height empty bands without allocating a row per slot', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Wide');
  matrix.addCell('Data!XFD1048576');
  const grid = matrix.sheets.Data;
  grid.fill(new Array(16385), 1, 524289);
  grid.copyWithin(524289, 1, 524289);
  assert.equal(grid[1048576].length, 16385);
  assert.equal(grid[524289].length, 16385);
  assert.equal(grid[1048576][16384], undefined);
  assert.equal(sheet.rowCount, 0);
  assert.deepEqual(
    matrix.map((c) => c.address),
    [],
  );
});

test('matrix copyWithin matches sparse array slices for every interval on a small empty grid', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const grid = book.definedNames.getMatrix('Sparse').findSheet({ sheetName: 'Data' }, true);
  const original = [, , 0, 4, 4, , 6];
  for (let target = 0; target <= original.length; target++) {
    for (let start = 0; start <= original.length; start++) {
      for (let end = start; end <= original.length; end++) {
        const expected = original.slice();
        grid.length = 0;
        grid.push(...expected.map((width) => new Array(width)));
        if (!target && start in expected && start < end) {
          assert.throws(() => grid.copyWithin(target, start, end), RangeError);
        } else {
          expected.copyWithin(target, start, end);
          grid.copyWithin(target, start, end);
        }
        assert.deepEqual(
          grid.map((row) => row.length),
          expected,
        );
      }
    }
  }
});

test('forwarded locations keep sheet and point fields on live grids and ordinary arrays', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Orders');
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  const bounds = { sheetName: sheet.name, top: 2, left: 2, bottom: 3, right: 3 };
  const point = { ...bounds, bottom: 2, right: 2, row: 2, col: 2, address: 'B2', $col$row: '$B$2' };
  names.addEx(bounds, 'Area');
  const grid = matrix.findSheet(bounds);
  const row = matrix.findSheetRow(grid, point);
  assert.equal(row[2].address, 'B2');
  assert.deepEqual(matrix.findCellEx(point), row[2]);
  const external = [];
  assert.equal(matrix.findSheetRow(external, point, true), external[2]);
  assert.deepEqual(external[2], []);
  matrix.removeCellEx(point);
  assert.equal(row[2], undefined);
  assert.equal(matrix.getCellEx(point).address, 'B2');
  names.removeEx(point, 'Area');
  assert.equal(row[2], undefined);
  matrix.addCellEx(bounds);
  names.addEx(point, 'One');
  names.removeAllNames(point);
  assert.equal(matrix.findCellEx(point), undefined);
  assert.deepEqual(names.getNames('Orders!B2'), []);
  assert.equal(sheet.rowCount, 0);
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    loaded.definedNames.getMatrix('Area').map((cell) => cell.address),
    ['C2', 'B3', 'C3'],
  );
});

test('unqualified or ambiguous location inputs fail before mutating named grids', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames,
    matrix = names.getMatrix('Area');
  const bare = { top: 2, left: 2, bottom: 3, right: 3 };
  const bounds = { ...bare, sheetName: 'Data' };
  matrix.addCellEx(bounds);
  const grid = matrix.findSheet(bounds);
  const before = names.model;
  const external = [];
  for (const input of [bare, { ...bare, sheetName: 'Missing' }]) {
    for (const run of [
      () => names.addEx(input, 'Area'),
      () => names.remove(input, 'Area'),
      () => names.removeEx(input, 'Area'),
      () => names.removeAllNames(input),
      () => matrix.addCellEx(input),
      () => matrix.findSheet(input, true),
    ])
      assert.throws(run, RangeError);
  }
  for (const input of [bare, bounds]) {
    assert.throws(() => matrix.findCellEx(input, true), RangeError);
    assert.throws(() => matrix.getCellEx(input), RangeError);
    assert.throws(() => matrix.removeCellEx(input), RangeError);
    assert.throws(() => matrix.findSheetRow(grid, input, true), RangeError);
    assert.throws(() => matrix.findSheetRow(external, input, true), RangeError);
  }
  assert.deepEqual(Object.keys(external), []);
  assert.deepEqual(Object.keys(matrix.sheets), ['Data']);
  assert.deepEqual(names.model, before);
});

test('matrix rows keep their widths while names add and remove areas in any order', () => {
  let seed = 5;
  const random = (limit) => {
    seed = (seed * 48271) % 2147483647;
    return seed % limit;
  };
  for (let round = 0; round < 400; round++) {
    const shape = new MatrixShape();
    const widths = new Map();
    for (let step = 0; step < 12; step++) {
      const top = 1 + random(30);
      const bottom = Math.min(30, top + random(8));
      const right = 1 + random(4);
      const kind = random(3);
      if (kind) shape.include({ top, bottom, right });
      else shape.fillRows(top, bottom, undefined);
      for (let row = top; row <= bottom; row++)
        if (kind) widths.set(row, Math.max(widths.get(row) ?? 0, right + 1));
        else widths.delete(row);
      for (let row = 0; row <= 31; row++) assert.equal(shape.width(row), widths.get(row));
      assert.deepEqual(
        [...shape.rows()],
        [...widths.keys()].sort((a, b) => a - b),
      );
    }
  }
});
