import assert from 'node:assert/strict';
import test from 'node:test';
import { normalizeViews } from '../dist/core/views.js';

test('normalizes and freezes zero or one frozen view', () => {
  assert.deepEqual(normalizeViews([]), []);
  const source = { state: 'frozen', xSplit: 1, ySplit: 2 };
  const result = normalizeViews([source]);
  assert.deepEqual(result, [{ state: 'frozen', xSplit: 1, ySplit: 2, topLeftCell: 'B3' }]);
  assert.ok(Object.isFrozen(result));
  assert.ok(Object.isFrozen(result[0]));
  assert.notEqual(result[0], source);
});

test('rejects invalid frozen views and scroll origins inside the frozen region', () => {
  for (const view of [
    { state: 'split', xSplit: 1 },
    { state: 'frozen', xSplit: 0, ySplit: 0 },
    { state: 'frozen', xSplit: -1, ySplit: 1 },
    { state: 'frozen', xSplit: 1.5 },
    { state: 'frozen', xSplit: 1, topLeftCell: 'A2' },
    { state: 'frozen', ySplit: 2, topLeftCell: 'B2' },
    { state: 'frozen', xSplit: 16_384 },
  ])
    assert.throws(() => normalizeViews([view]));
  assert.throws(() => normalizeViews([{}, {}]));
});

import { Workbook } from 'excelts';
import { unzipSync, strFromU8 } from 'fflate';
test('frozen settings use the correct active pane and clear cleanly', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Frozen', { views: [{ state: 'frozen', ySplit: 2 }] });
  const xml = async () =>
    strFromU8(unzipSync(await book.xlsx.writeBuffer())['xl/worksheets/sheet1.xml']);
  assert.match(await xml(), /topLeftCell="A3" activePane="bottomLeft"/);
  sheet.views = [{ state: 'frozen', xSplit: 2, topLeftCell: '$d$1' }];
  assert.match(await xml(), /topLeftCell="D1" activePane="topRight"/);
  sheet.views = [{ state: 'frozen', xSplit: 1, ySplit: 1 }];
  assert.match(await xml(), /topLeftCell="B2" activePane="bottomRight"/);
  sheet.views = [];
  assert.doesNotMatch(await xml(), /<pane/);
});
