import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

test('worksheet dimensions are independent editable snapshots with an initially empty extent', () => {
  const sheet = new Workbook().addWorksheet();
  const dim = sheet.dimensions;
  assert.equal(dim.range, 'A1:A1');
  dim.expandToAddress('F7');
  assert.equal(dim.shortRange, 'F7');
  dim.expandRow(sheet.getRow(3));
  assert.equal(dim.range, 'F7:F7');
  sheet.getCell('C3').value = 'a';
  sheet.getCell('H3').value = 0;
  dim.expandRow(sheet.getRow(3));
  assert.equal(dim.range, 'C3:H7');
  sheet.mergeCells('A1:B2');
  assert.equal(sheet.dimensions.range, 'A1:H3');
  dim.decode([2, 2, 4, 4, 'North West']);
  assert.equal(dim.range, "'North West'!B2:D4");
  assert.equal(dim.$range, "'North West'!$B$2:$D$4");
  assert.equal(dim.count, 9);
  assert.equal(sheet.dimensions.range, 'A1:H3');
  assert.equal(sheet.getCell('B2').master.address, 'A1');
});
test('decode accepts coordinates, qualified names, reversed corners, tuples and copies', () => {
  const r = new Workbook().addWorksheet().dimensions;
  r.decode("'O''Brien'!$D$4:$B$2");
  assert.equal(r.sheetName, "O'Brien");
  assert.equal(r.range, "'O''Brien'!B2:D4");
  assert.equal(r.contains("'O''Brien'!C3"), true);
  assert.equal(r.contains('Other!C3'), false);
  assert.equal(r.containsEx({ row: 3, col: 3, sheetName: 'Other' }), false);
  const other = new Workbook().addWorksheet().dimensions;
  other.decode(r);
  r.sheetName = 'Other';
  assert.equal(other.intersects(r), false);
  r.decode(['B2', 'C3']);
  assert.equal(other.intersects(r), true);
  r.decode('D4', 'C2', 'East');
  assert.equal(r.range, 'East!C2:D4');
  r.decode(7, 6, 2, 3);
  assert.equal(r.range, 'C2:F7');
  r.decode({ top: 2, left: 2, bottom: 2, right: 2 });
  assert.equal(r.$shortRange, '$B$2');
  r.expand(1, 1, 4, 3);
  assert.equal(String(r), 'A1:C4');
  r.decode();
  r.expand(7, 3, 8, 5);
  assert.equal(r.range, 'C7:E8');
});
test('range changes validate before updating the snapshot', () => {
  const s = new Workbook().addWorksheet();
  const r = s.dimensions;
  r.decode('Sales!A1:D4');
  for (const action of [
    () => r.decode('A0'),
    () => r.expandToAddress('XFE2'),
    () => r.expand(0, 1, 1, 1),
    () => r.decode('A1', 'B2', 'Bad/Sheet'),
    () => {
      r.left = 6;
    },
    () => r.decode('Foo!B2:Other!D4'),
  ]) {
    assert.throws(action, RangeError);
    assert.equal(r.range, 'Sales!A1:D4');
  }
  r.bottom = 6;
  r.right = 6;
  r.top = 2;
  r.left = 2;
  assert.equal(r.range, 'Sales!B2:F6');
});

test('dimension model keeps zero bounds until expansion and remains live across edits', () => {
  const sheet = new Workbook().addWorksheet();
  const range = sheet.dimensions;
  const model = range.model;
  assert.deepEqual(model, { top: 0, left: 0, bottom: 0, right: 0 });
  assert.equal(range.range, 'A1:A1');
  range.expandToAddress('E8');
  assert.equal(range.model, model);
  assert.deepEqual(model, { top: 8, left: 5, bottom: 8, right: 5 });
  model.top = 4;
  model.left = 2;
  model.sheetName = 'Report';
  range.right = 6;
  assert.equal(range.range, 'Report!B4:F8');
  assert.equal(model.right, 6);
  range.setTLBR(1, 1, 3, 3, 'New');
  assert.notEqual(range.model, model);
  assert.equal(model.sheetName, 'Report');
  model.right = 8;
  assert.equal(range.range, 'New!A1:C3');
  assert.equal(sheet.dimensions.range, 'A1:A1');
});

test('dimension model replacement validates a complete snapshot and preserves the prior bounds on errors', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('D3').value = 1;
  const range = sheet.dimensions;
  assert.deepEqual(range.model, { top: 3, left: 4, bottom: 3, right: 4 });
  const next = { top: 4, left: 2, bottom: 7, right: 5, sheetName: 'Data' };
  range.model = next;
  next.left = 3;
  assert.equal(range.range, 'Data!B4:E7');
  for (const edit of [
    () => {
      range.model.top = 8;
    },
    () => {
      range.model.right = 0;
    },
    () => {
      range.model.sheetName = 'Bad/Sheet';
    },
    () => {
      range.model = { ...next, bottom: 1 };
    },
    () => {
      range.model = { ...next, top: 0 };
    },
  ]) {
    assert.throws(edit, RangeError);
    assert.equal(range.range, 'Data!B4:E7');
  }
  range.model = { top: 0, left: 0, bottom: 0, right: 0 };
  range.expandToAddress('C3');
  assert.equal(range.range, 'C3:C3');
  assert.equal(sheet.dimensions.range, 'D3:D3');
});
