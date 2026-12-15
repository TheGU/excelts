import assert from 'node:assert/strict';
import test from 'node:test';
import { Range } from '../dist/core/range.js';
import { spliceRange } from '../dist/core/splice.js';

const strings = (ranges) => ranges.map((r) => r.range);
test('splits ranges across inserted rows and columns', () => {
  assert.deepEqual(strings(spliceRange(new Range(2, 3, 8, 7), 'row', 5, 0, 2)), [
    'C2:G4',
    'C7:G10',
  ]);
  assert.deepEqual(strings(spliceRange(new Range(2, 3, 8, 7), 'column', 5, 0, 2)), [
    'C2:D8',
    'G2:I8',
  ]);
});
test('drops deleted coordinates and coalesces deletion edges', () => {
  assert.deepEqual(strings(spliceRange(new Range(2, 3, 10, 7), 'row', 5, 3, 0)), ['C2:G7']);
  assert.deepEqual(strings(spliceRange(new Range(2, 3, 10, 7), 'column', 5, 3, 0)), ['C2:D10']);
  assert.deepEqual(spliceRange(new Range(5, 1, 7, 1), 'row', 5, 3, 0), []);
});
test('keeps full sheet ranges sparse and rejects loss beyond grid bounds', () => {
  const sheet = new Range(1, 1, 1048576, 16384);
  assert.deepEqual(strings(spliceRange(sheet, 'row', 900000, 10, 0)), ['A1:XFD1048566']);
  assert.throws(() => spliceRange(sheet, 'row', 900000, 0, 10), RangeError);
});
