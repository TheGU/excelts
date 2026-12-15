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
    { state: 'split', xSplit: -1 },
    { state: 'frozen', xSplit: 0, ySplit: 0 },
    { state: 'frozen', xSplit: -1, ySplit: 1 },
    { state: 'frozen', xSplit: 1.5 },
    { state: 'frozen', xSplit: 1, topLeftCell: 'A2' },
    { state: 'frozen', ySplit: 2, topLeftCell: 'B2' },
    { state: 'frozen', xSplit: 16_384 },
  ])
    assert.throws(() => normalizeViews([view]));
  assert.throws(() => normalizeViews([{ state: 'normal', zoomScale: 401 }]));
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

test('split panes and normal display options survive load with distinct workbook windows', async () => {
  const book = new Workbook();
  book.views = [{ x: 10 }, { x: 20 }];
  const views = [
    {
      state: 'normal',
      rightToLeft: true,
      showGridLines: false,
      showRowColHeaders: false,
      showRuler: false,
      activeCell: 'C3',
      zoomScale: 120,
      zoomScaleNormal: 90,
      style: 'pageLayout',
    },
    {
      state: 'split',
      xSplit: 1250.5,
      ySplit: 800,
      topLeftCell: 'C7',
      activePane: 'topRight',
      activeCell: 'G2',
    },
  ];
  const sheet = book.addWorksheet('Windows', { views });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().views, sheet.views);
  assert.throws(() => {
    sheet.views = [{ state: 'normal', activeCell: 'bad' }];
  });
  assert.throws(() => {
    sheet.views = [{ state: 'split', xSplit: 1, activePane: 'outside' }];
  });
  assert.equal(sheet.views[0].zoomScale, 120);
});

test('range and object autofilters, escaped headers and footers are preserved', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report', {
    headerFooter: {
      differentFirst: true,
      firstHeader: '&CReport <Q4>',
      oddFooter: '&RPage &P of &N',
    },
  });
  sheet.autoFilter = { from: '$b$2', to: { row: 4, column: 5 } };
  const other = book.addWorksheet();
  other.autoFilter = 'A1:C2';
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().autoFilter, 'B2:E4');
  assert.equal(copy.getWorksheet(2).autoFilter, 'A1:C2');
  assert.equal(copy.getWorksheet().headerFooter.oddFooter, sheet.headerFooter.oddFooter);
  assert.equal(copy.getWorksheet().headerFooter.firstHeader, sheet.headerFooter.firstHeader);
  assert.throws(() => {
    sheet.autoFilter = 'B1:Z99999999';
  });
});
