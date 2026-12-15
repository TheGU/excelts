import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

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
