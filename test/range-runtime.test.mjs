import { Workbook } from '@thegu/excelts';
import test from 'node:test';
import assert from 'node:assert/strict';
test('range runtime setters normalize reversed corners and enumerate by column', () => {
  const range = new Workbook().addWorksheet().dimensions;
  range.setTLBR('C3', 'B2', 'Sample');
  assert.equal(range.range, 'Sample!B2:C3');
  const visited = [];
  range.forEachAddress((...args) => visited.push(args));
  assert.deepEqual(visited, [
    ['B2', 2, 2],
    ['B3', 3, 2],
    ['C2', 2, 3],
    ['C3', 3, 3],
  ]);
  range.setTLBR(2, 28, 1, 27);
  assert.equal(range.range, 'AA1:AB2');
  assert.throws(() => range.setTLBR(0, 1, 1, 2));
  assert.equal(range.range, 'AA1:AB2');
});
