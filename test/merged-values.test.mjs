import { storedCell, storedRow } from './sparse-handles.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

test('row values snapshot horizontal followers with one-based sparse slots', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('B2:D2');
  sheet.getCell('B2').value = 'joined';
  const untouched = storedCell(sheet, 'C2');
  assert.equal(untouched, undefined);

  assert.deepEqual(sheet.getRow(2).values, [, , 'joined', 'joined', 'joined']);
  assert.equal(storedCell(sheet, 'C2'), undefined);
  sheet.getCell('D2');
  assert.deepEqual(sheet.getRow(2).values, [, , 'joined', 'joined', 'joined']);
});

test('column values preserve vertical spans and represent blank masters sparsely', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('C2:C4');
  sheet.getCell('C2').value = 'vertical';
  sheet.mergeCells('E2:E4');

  assert.deepEqual(sheet.getColumn(3).values, [, , 'vertical', 'vertical', 'vertical']);
  assert.deepEqual(sheet.getColumn(5).values, [, , , null, null]);
  assert.equal(storedCell(sheet, 'C3'), undefined);
  assert.equal(storedCell(sheet, 'E4'), undefined);
  sheet.getCell('C4');
  sheet.getCell('E3');
  assert.deepEqual(sheet.getColumn(3).values, [, , 'vertical', 'vertical', 'vertical']);
  assert.deepEqual(sheet.getColumn(5).values, [, , , null, null]);
});

test('sheet values keep sparse rows, expand merge followers and return null for blank followers', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('B2:D2');
  sheet.getCell('B2').value = 7;
  sheet.mergeCells('C4:C6');
  sheet.getRow(8);

  const expected = [, , [, , 7, 7, 7], , [], [, , , null], [, , , null], , []];
  assert.deepEqual(sheet.getSheetValues(), expected);
  assert.equal(storedCell(sheet, 'D2'), undefined);
  assert.equal(storedCell(sheet, 'C5'), undefined);
  assert.equal(storedRow(sheet, 5), undefined);
  sheet.getCell('D2');
  sheet.getCell('C5');
  assert.deepEqual(sheet.getSheetValues(), expected);
  assert.equal(sheet.findRow(7), undefined);
});

test('direct merge followers expose the same editable date as their master', () => {
  const sheet = new Workbook().addWorksheet();
  const date = new Date('2025-01-02T03:04:05.000Z');
  const master = sheet.getCell('B2');
  master.value = date;
  sheet.getCell('C2').merge(master);
  sheet.getCell('D2').merge(master);

  const values = sheet.getRow(2).values;
  assert.deepEqual(values, [, , date, date, date]);
  assert.ok(values[2] instanceof Date);
  assert.ok(values[3] instanceof Date);
  assert.ok(values[4] instanceof Date);
  assert.equal(values[2], values[3]);
  assert.equal(values[3], values[4]);
  values[3].setUTCFullYear(2030);
  assert.equal(values[2].getUTCFullYear(), 2030);
  assert.equal(values[4].getUTCFullYear(), 2030);
  assert.equal(master.value.getUTCFullYear(), 2030);
});

test('merged row, column and sheet values copy formula records and share cached dates', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = {
    formula: 'DATE(2025,1,2)',
    result: new Date('2025-01-02T00:00:00Z'),
  };
  sheet.mergeCells('A1:C3');
  const all = sheet.getSheetValues();
  const row = sheet.getRow(2).values;
  const col = sheet.getColumn(3).values;
  for (const values of [row, col, all[3]]) {
    assert.notEqual(values[1], values[2]);
    assert.equal(values[1].result, values[2].result);
    assert.equal(values[3].result, sheet.getCell('A1').result);
  }
  row[2].result.setUTCFullYear(1999);
  assert.equal(sheet.getCell('A1').result.getUTCFullYear(), 1999);
  assert.equal(col[3].result.getUTCFullYear(), 1999);
  assert.equal(all[3][1].result.getUTCFullYear(), 1999);
  assert.equal(storedCell(sheet, 'B2'), undefined);
  assert.equal(storedRow(sheet, 3), undefined);
});
