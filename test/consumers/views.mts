import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Views');

worksheet.views = [
  { state: 'frozen' },
  { state: 'frozen', xSplit: 0, ySplit: 0, activeCell: 'C5' },
  { state: 'split' },
  { state: 'split', xSplit: 0, ySplit: 0, activePane: 'topLeft' },
];

worksheet.views = [
  {
    state: 'frozen',
    xSplit: 2,
    ySplit: 3,
    topLeftCell: 'G10',
    activeCell: 'A1',
    rightToLeft: true,
    showRuler: false,
    showRowColHeaders: false,
    showGridLines: false,
    zoomScale: 85,
    zoomScaleNormal: 100,
    style: 'pageBreakPreview',
  },
];

worksheet.views = [
  {
    state: 'split',
    xSplit: 2000,
    ySplit: 3000,
    topLeftCell: 'G10',
    activeCell: 'A1',
    activePane: 'bottomRight',
    rightToLeft: true,
    showRuler: false,
    showRowColHeaders: true,
    showGridLines: true,
    zoomScale: 90,
    zoomScaleNormal: 100,
    style: 'pageLayout',
  },
];

worksheet.autoFilter = 'A1:C1';
worksheet.autoFilter = { from: 'A1', to: 'C1' };
worksheet.autoFilter = {
  from: { row: 3, column: 1 },
  to: { row: 5, column: 12 },
};
worksheet.autoFilter = { from: 'D3', to: { row: 7, column: 5 } };

const second = workbook.addWorksheet('Second');
second.views = worksheet.views;
second.autoFilter = worksheet.autoFilter;
second.headerFooter = worksheet.headerFooter = { oddHeader: '&CShared' };
second.pageSetup = worksheet.pageSetup = { orientation: 'landscape' };
const copied = new Excel.Workbook();
copied.model = structuredClone(workbook.model);
copied.getWorksheet('Second')!.headerFooter.oddHeader = '&CChanged';

const split = worksheet.views[0];
if (split.state === 'split') {
  split.activePane = 'bottomLeft';
  split.xSplit = 1750;
}
worksheet.views.push({ state: 'frozen', xSplit: 1 });
for (const view of worksheet.views) {
  view.zoomScale = 120;
  view.activeCell = 'D4';
  view.showGridLines = false;
  if (view.state === 'frozen') {
    view.ySplit = 2;
    view.topLeftCell = 'B3';
  }
}
