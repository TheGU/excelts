// ExcelJS 4.4.0 README, Frozen Views through Auto filters.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync, strToU8, zipSync } from 'fflate';
import * as ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];
const frozen = { state: 'frozen', xSplit: 2, ySplit: 3, topLeftCell: 'G10', activeCell: 'A1' };
const split = { state: 'split', xSplit: 2000, ySplit: 3000, topLeftCell: 'G10', activeCell: 'A1' };
const normal = {
  state: 'normal',
  style: 'pageLayout',
  rightToLeft: true,
  showRuler: false,
  showRowColHeaders: false,
  showGridLines: false,
  zoomScale: 85,
  zoomScaleNormal: 90,
  activeCell: 'C3',
};
const views = [
  frozen,
  split,
  normal,
  { ...split, activePane: 'topRight' },
  { ...split, activePane: 'bottomRight' },
  { ...split, activePane: 'bottomLeft' },
  { ...split, activePane: 'topLeft' },
  { ...frozen, style: 'pageBreakPreview' },
];
const filters = [
  ['A1:C1', 'A1:C1'],
  [{ from: 'A1', to: 'C1' }, 'A1:C1'],
  [{ from: { row: 3, column: 1 }, to: { row: 5, column: 12 } }, 'A3:L5'],
  [{ from: 'D3', to: { row: 7, column: 5 } }, 'D3:E7'],
];
const defaults = {
  workbookViewId: 0,
  rightToLeft: false,
  showRuler: true,
  showRowColHeaders: true,
  showGridLines: true,
  zoomScale: 100,
  zoomScaleNormal: 100,
};

for (const writer of libraries) {
  const book = new writer.Workbook();
  for (const [i, view] of views.entries()) {
    const sheet = book.addWorksheet('View' + i);
    sheet.views = [{ ...view }];
    assert.deepEqual(sheet.views, [view]);
    const filter = structuredClone(filters[i % filters.length][0]);
    sheet.autoFilter = filter;
    assert.equal(sheet.autoFilter, filter);
    if (i === 7) filter.to.column = 8;
    sheet.getCell('A1').value = 'Header';
  }
  const bytes = await book.xlsx.writeBuffer();
  const parts = unzipSync(bytes);
  for (const [i, view] of views.entries()) {
    const xml = strFromU8(parts['xl/worksheets/sheet' + (i + 1) + '.xml']);
    const range = i === 7 ? 'D3:H7' : filters[i % filters.length][1];
    assert.ok(xml.includes('<autoFilter ref="' + range + '"'));
    assert.ok(xml.includes('activeCell="' + view.activeCell + '"'));
    if (view.state !== 'normal') assert.ok(xml.includes('topLeftCell="G10"'));
    if (view.state === 'frozen')
      assert.match(xml, /<pane\b[^>]*activePane="bottomRight"[^>]*state="frozen"/);
    if (view.activePane === 'topLeft') assert.doesNotMatch(xml, /activePane=|<selection pane=/);
  }
  for (const reader of libraries) {
    const copy = await new reader.Workbook().xlsx.load(bytes);
    for (const [i, view] of views.entries()) {
      const sheet = copy.getWorksheet('View' + i);
      const expected = { ...defaults, ...view };
      if (view.state === 'split') expected.activePane ??= 'topLeft';
      assert.deepEqual(sheet.views, [expected]);
      assert.equal(sheet.autoFilter, i === 7 ? 'D3:H7' : filters[i % filters.length][1]);
    }
  }
  const path = 'xl/worksheets/sheet2.xml';
  const xml = strFromU8(parts[path]);
  for (const [selections, activeCell] of [
    [
      '<selection pane="topLeft" activeCell="B2"/><selection pane="bottomRight" activeCell="D4"/>',
      'B2',
    ],
    ['<selection pane="bottomRight" activeCell="D4"/>', undefined],
  ]) {
    parts[path] = strToU8(xml.replace(/<selection\b[^>]*\/>/, selections));
    const edited = zipSync(parts);
    for (const reader of libraries) {
      const copy = await new reader.Workbook().xlsx.load(edited);
      assert.equal(copy.getWorksheet('View1').views[0].activeCell, activeCell);
    }
  }
}
console.log(
  'Matched 4 worksheet view and filter blocks, 32 sheet transfers and 8 pane selection checks',
);
