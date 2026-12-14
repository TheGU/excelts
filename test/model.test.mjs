import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import test from 'node:test';
import ExcelTS, { Workbook } from 'excelts';
import { report, snapshot } from './fixture.mjs';

test('both import styles and Node require share the same class', () => {
  assert.equal(ExcelTS.Workbook, Workbook);
  assert.equal(createRequire(import.meta.url)('excelts').Workbook, Workbook);
});

test('ExcelJS 4.4.0 workflow retains values, types and order', () => {
  const book = report(Workbook);
  assert.deepEqual(snapshot(book), [
    {
      name: 'R&D "Q4"',
      id: 1,
      rows: [
        [
          1,
          [
            ['A1', 'ID'],
            ['B1', 'Name'],
          ],
        ],
        [
          2,
          [
            ['A2', 1],
            ['B2', ' Ada & 李 <3 '],
          ],
        ],
        [
          3,
          [
            ['A3', 0],
            ['B3', false],
            ['C3', ''],
            ['E3', true],
            ['F3', '=1+1'],
          ],
        ],
        [6, [['B6', -12.5]]],
        [8, [['AA8', 'line 1\r\nline 2']]],
      ],
    },
    {
      name: 'รายงาน',
      id: 2,
      rows: [
        [
          1,
          [
            ['A1', 'Name'],
            ['B1', '😄'],
          ],
        ],
      ],
    },
  ]);
  assert.equal(book.getWorksheet(), book.getWorksheet(1));
  assert.equal(book.getWorksheet('รายงาน'), book.worksheets[1]);
  assert.equal(book.getWorksheet('unknown'), undefined);
  assert.equal(book.getWorksheet().getCell('$B$2'), book.getWorksheet(1).getRow(2).getCell('name'));
});

test('invalid and conflicting names leave the workbook unchanged', () => {
  const book = new Workbook();
  assert.equal(book.addWorksheet().name, 'sheet1');
  for (const name of [
    'SHEET1',
    '',
    'a'.repeat(32),
    'History',
    "'a",
    "a'",
    '\u0000',
    '\ud800',
    ...'*?:/\\[]',
  ]) {
    assert.throws(() => book.addWorksheet(name));
  }
  assert.equal(book.addWorksheet().id, 2);
  book.worksheets.pop();
  assert.equal(book.worksheets.length, 2);
});

test('sparse addresses, identity and Excel grid boundaries', () => {
  const sheet = new Workbook().addWorksheet();
  const last = sheet.getCell('XFD1048576');
  assert.equal(last, sheet.getCell(1048576, 16384));
  assert.equal(sheet.findRow(1), undefined);
  assert.equal(sheet.rowCount, 1048576);
  assert.throws(() => sheet.addRow([1]), RangeError);
  last.value = 3;
  const addresses = [];
  sheet.getCell('a1').value = 1;
  sheet.getCell('AB1').value = 2;
  sheet.getCell('Z1').value = null;
  sheet.eachRow((row) => row.eachCell((cell) => addresses.push(cell.address)));
  assert.deepEqual(addresses, ['A1', 'AB1', 'XFD1048576']);
});

test('column labels round-trip over the entire grid', () => {
  const sheet = new Workbook().addWorksheet();
  for (let i = 1; i <= 16384; i++) {
    const cell = sheet.getCell(1, i);
    assert.equal(sheet.getCell(cell.address), cell);
  }
});

test('invalid coordinates fail before creating rows', () => {
  const sheet = new Workbook().addWorksheet();
  for (const address of ['A0', 'A01', 'A1:B2', 'A1!', 'XFE1', 'A1048577', '1A', 'A', '']) {
    assert.throws(() => sheet.getCell(address), RangeError);
  }
  for (const index of [NaN, Infinity, -1, 0, 1.2, 1048577]) {
    assert.throws(() => sheet.getCell(index, 1), RangeError);
    assert.throws(() => sheet.getCell(5, index), RangeError);
  }
  assert.equal(sheet.rowCount, 0);
});

test('index-zero holes distinguish sparse from dense array input', () => {
  const sheet = new Workbook().addWorksheet();
  const sparse = [];
  sparse[1] = 1;
  sparse[3] = 3;
  assert.deepEqual(sheet.addRow(sparse).values, sparse);
  assert.deepEqual(sheet.addRow([1, undefined, 3]).values, sparse);
  assert.equal(sheet.addRow([undefined, 2]).getCell(2).value, 2);
});

test('invalid data cannot partially attach rows or replace good values', () => {
  const sheet = new Workbook().addWorksheet();
  const cell = sheet.getCell('A1');
  cell.value = 'before';
  for (const input of [
    NaN,
    Infinity,
    { formula: '=1+1' },
    new Date(NaN),
    'a'.repeat(32768),
    '\ud800',
  ]) {
    assert.throws(() => {
      cell.value = input;
    });
    assert.throws(() => sheet.addRow([1, input]));
  }
  assert.equal(cell.value, 'before');
  assert.equal(sheet.rowCount, 1);
});

test('column keys use own properties and validation precedes header mutation', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: 'constructor', header: 'First' }, { key: '__proto__' }];
  const row = sheet.addRow({ ['__proto__']: false });
  assert.equal(row.getCell('constructor').value, null);
  assert.equal(row.getCell('__proto__').value, false);
  for (const definition of [{ key: 'a' }, { width: NaN }, { width: 256 }, { header: 3 }]) {
    assert.throws(() => {
      sheet.columns = [{ header: 'Changed', key: 'a' }, definition];
    });
  }
  assert.equal(sheet.getCell('A1').value, 'First');
  sheet.columns = [{ key: 'replacement' }];
  assert.equal(row.getCell(1), row.getCell('replacement'));
  assert.throws(() => row.getCell('constructor'));
});
