import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';
import { Anchor } from '../dist/core/anchor.js';

test('fractional anchors convert to native coordinates and back', () => {
  const sheet = new Workbook().addWorksheet();
  const anchor = new Anchor(sheet, { col: 1.5, row: 2.5 });
  assert.deepEqual(anchor.model, {
    nativeCol: 1,
    nativeRow: 2,
    nativeColOff: 320000,
    nativeRowOff: 90000,
  });
  assert.equal(anchor.col, 1.5);
  assert.equal(anchor.row, 2.5);
});

test('anchors use defined column widths and row heights', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getColumn(1).width = 20;
  sheet.getRow(1).height = 32;
  const anchor = new Anchor(sheet, { col: 0.5, row: 0.5 });
  assert.equal(anchor.nativeColOff, 100000);
  assert.equal(anchor.nativeRowOff, 160000);
});

test('native anchor positions validate integer offsets and grid bounds', () => {
  const sheet = new Workbook().addWorksheet();
  assert.throws(
    () => new Anchor(sheet, { nativeCol: 0, nativeRow: 0, nativeColOff: -1, nativeRowOff: 0 }),
    RangeError,
  );
  assert.throws(() => new Anchor(sheet, { col: 16385, row: 0 }), RangeError);
  assert.throws(() => new Anchor(sheet, { col: 0, row: Number.NaN }), RangeError);
});

test('a very narrow column still has a finite anchor position', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getColumn(1).width = 0.00001;
  const anchor = new Anchor(sheet, { col: 0, row: 0 });
  assert.equal(anchor.col, 0);
});
