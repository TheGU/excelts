import assert from 'node:assert/strict';
import test from 'node:test';
import { Range } from '../dist/core/range.js';

test('formats immutable ranges like ExcelJS dimensions', () => {
  const range = new Range(2, 2, 5, 4);
  assert.equal(range.tl, 'B2');
  assert.equal(range.br, 'D5');
  assert.equal(range['$t$l'], '$B$2');
  assert.equal(range['$b$r'], '$D$5');
  assert.equal(range['$range'], '$B$2:$D$5');
  assert.equal(range.shortRange, 'B2:D5');
  assert.equal(range['$shortRange'], '$B$2:$D$5');
  assert.equal(range.count, 12);
  assert.equal(range.toString(), 'B2:D5');
  assert.ok(Object.isFrozen(range));
});

test('single cell short ranges and containsEx', () => {
  const range = new Range(3, 3, 3, 3);
  assert.equal(range.shortRange, 'C3');
  assert.equal(range['$shortRange'], '$C$3');
  assert.equal(range.containsEx({ row: 3, col: 3 }), true);
  assert.equal(range.containsEx({ row: 3, col: 4 }), false);
});
