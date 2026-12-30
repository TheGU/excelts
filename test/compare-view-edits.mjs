#!/usr/bin/env node
// Compare mutable worksheet view edits across document and streaming XLSX transfers.
// Usage: node test/compare-view-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const initialViews = {
  Normal: {
    state: 'normal',
    showGridLines: true,
    showRowColHeaders: true,
    zoomScale: 100,
    activeCell: 'A1',
  },
  Frozen: { state: 'frozen', xSplit: 1, ySplit: 1, topLeftCell: 'B2', activeCell: 'B2' },
  Split: {
    state: 'split',
    xSplit: 1000,
    ySplit: 2000,
    topLeftCell: 'B2',
    activePane: 'bottomRight',
    activeCell: 'B2',
  },
};

function editView(sheet, name) {
  const view = sheet.views[0];
  view.showGridLines = false;
  view.showRowColHeaders = false;
  view.rightToLeft = true;
  view.showRuler = false;
  view.zoomScale = 123;
  view.zoomScaleNormal = 87;
  view.activeCell = 'D4';
  if (name === 'Frozen') {
    view.xSplit = 2;
    view.ySplit = 3;
    view.topLeftCell = 'C4';
  } else if (name === 'Split') {
    view.xSplit = 1500;
    view.ySplit = 2500;
    view.topLeftCell = 'C4';
    view.activePane = 'topRight';
  }
}

function expectedView(name) {
  return {
    ...initialViews[name],
    showGridLines: false,
    showRowColHeaders: false,
    rightToLeft: true,
    showRuler: false,
    zoomScale: 123,
    zoomScaleNormal: 87,
    activeCell: 'D4',
    ...(name === 'Frozen' && { xSplit: 2, ySplit: 3, topLeftCell: 'C4' }),
    ...(name === 'Split' && {
      xSplit: 1500,
      ySplit: 2500,
      topLeftCell: 'C4',
      activePane: 'topRight',
    }),
  };
}

function makeBook(Lib, streaming) {
  const book = streaming ? new Lib.stream.xlsx.WorkbookWriter() : new Lib.Workbook();
  const sheets = {};
  for (const [name, view] of Object.entries(initialViews)) {
    const supplied = [structuredClone(view)];
    const sheet = book.addWorksheet(name, { views: supplied });
    assert.equal(sheet.views, supplied, `${name} keeps the supplied views array`);
    assert.equal(sheet.views[0], supplied[0], `${name} keeps the supplied view entry`);
    if (streaming) {
      assert.throws(() => (sheet.views = supplied), TypeError);
    } else {
      const reassigned = [structuredClone(view)];
      sheet.views = reassigned;
      assert.equal(sheet.views, reassigned, `${name} keeps an assigned views array`);
      assert.equal(sheet.views[0], reassigned[0], `${name} keeps an assigned view entry`);
    }
    editView(sheet, name);
    sheet.addRow([name]);
    sheets[name] = sheet;
  }
  return { book, sheets, streaming };
}

async function bytesOf(state) {
  if (state.streaming) {
    for (const sheet of Object.values(state.sheets)) {
      sheet.commit();
      sheet.views[0].zoomScale = 222;
    }
    await state.book.commit();
    return state.book.stream.read();
  }
  return state.book.xlsx.writeBuffer();
}

function assertViews(book, streaming) {
  for (const [name, initial] of Object.entries(initialViews)) {
    const view = book.getWorksheet(name).views[0];
    const expected = streaming ? initial : expectedView(name);
    for (const [key, value] of Object.entries(expected))
      assert.equal(view[key], value, `${name}.${key}`);
  }
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await bytesOf(makeBook(Writer, streaming));
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      assertViews(copy, streaming);
      // Views on loaded document worksheets remain mutable through a subsequent save.
      const normal = copy.getWorksheet('Normal').views[0];
      normal.showGridLines = true;
      normal.activeCell = 'E5';
      normal.zoomScale = 90;
      const frozen = copy.getWorksheet('Frozen').views[0];
      frozen.xSplit = 3;
      frozen.ySplit = 2;
      frozen.topLeftCell = 'D3';
      const split = copy.getWorksheet('Split').views[0];
      split.activePane = 'bottomLeft';
      split.xSplit = 1750;
      const savedAgain = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        const finalBook = await new SecondReader.Workbook().xlsx.load(savedAgain);
        assert.equal(finalBook.getWorksheet('Normal').views[0].showGridLines, true);
        assert.equal(finalBook.getWorksheet('Normal').views[0].activeCell, 'E5');
        assert.equal(finalBook.getWorksheet('Normal').views[0].zoomScale, 90);
        assert.equal(finalBook.getWorksheet('Frozen').views[0].xSplit, 3);
        assert.equal(finalBook.getWorksheet('Frozen').views[0].ySplit, 2);
        assert.equal(finalBook.getWorksheet('Frozen').views[0].topLeftCell, 'D3');
        assert.equal(finalBook.getWorksheet('Split').views[0].activePane, 'bottomLeft');
        assert.equal(finalBook.getWorksheet('Split').views[0].xSplit, 1750);
      }
    }
  }
}

console.log(
  `Verified mutable worksheet views across ${libraries.length ** 2 * 2} writer-reader cases and ${libraries.length ** 3 * 2} second document saves; streaming retained addWorksheet-time settings`,
);
