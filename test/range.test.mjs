import assert from 'node:assert/strict';
import test from 'node:test';
import { Range } from '../lib/core/range.js';

test('constructs and formats immutable ranges', () => {
  const range = new Range(1, 1, 2, 28);
  assert.equal(range.range, 'A1:AB2');
  assert.deepEqual([range.top, range.left, range.bottom, range.right], [1, 1, 2, 28]);
  assert.ok(Object.isFrozen(range));
  assert.throws(() => new Range(2, 1, 1, 1), RangeError);
  assert.throws(() => new Range(1, 2, 1, 1), RangeError);
  assert.throws(() => new Range(0, 1, 1, 1), RangeError);
});

test('parses single cells, rectangular ranges, and rejects malformed addresses', () => {
  assert.equal(Range.parse('A1').range, 'A1:A1');
  assert.equal(Range.parse('$b$2:C3').range, 'B2:C3');
  for (const address of ['', 'A1:B2:C3', 'B2:A1', 'A0', 'XFE1']) {
    assert.throws(() => Range.parse(address), RangeError);
  }
});

test('contains validates coordinates and intersection includes touching cells', () => {
  const range = Range.parse('B2:C3');
  assert.equal(range.contains(2, 2), true);
  assert.equal(range.contains(3, 3), true);
  assert.equal(range.contains(4, 3), false);
  assert.throws(() => range.contains(0, 1), RangeError);
  assert.equal(range.intersects(Range.parse('C3:D4')), true);
  assert.equal(range.intersects(Range.parse('D3:E4')), false);
});

import { Workbook } from '@thegu/excelts';
import { strFromU8, unzipSync } from 'fflate';

test('used dimensions follow data and formatting without populating gaps', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  assert.equal(sheet.dimensions.range, 'A1:A1');
  sheet.getCell('A1');
  sheet.getCell('C5').value = 0;
  sheet.getCell('D2').font = { bold: true };
  sheet.getRow(2).height = 32;
  assert.equal(sheet.dimensions.range, 'C2:D5');
  const xml = strFromU8(unzipSync(await book.xlsx.writeBuffer())['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<dimension ref="C2:D5"/);
  assert.match(xml, /<row r="2" ht="32" customHeight="1"/);
  assert.throws(() => {
    sheet.getRow(2).height = Infinity;
  });
  assert.equal(sheet.getRow(2).height, 32);
  sheet.getCell('C5').value = null;
  assert.equal(sheet.dimensions.range, 'D2:D2');
});
