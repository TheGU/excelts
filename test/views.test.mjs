import assert from 'node:assert/strict';
import test from 'node:test';
import { normalizeViews } from '../lib/core/views.js';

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
    { state: 'frozen', xSplit: NaN },
    { state: 'split', ySplit: Infinity },
    { state: 'frozen', xSplit: -1, ySplit: 1 },
    { state: 'frozen', xSplit: 1.5 },
    { state: 'frozen', xSplit: 16_384 },
  ])
    assert.throws(() => normalizeViews([view]));
  assert.throws(() => normalizeViews([{ state: 'normal', zoomScale: 401 }]));
  // A corner inside the frozen part moves to the first cell that scrolls.
  const [moved] = normalizeViews([{ state: 'frozen', ySplit: 2, topLeftCell: 'B2' }]);
  assert.equal(moved.topLeftCell, 'B3');
});

import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';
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
  assert.deepEqual(copy.getWorksheet().views, [
    { ...views[0], workbookViewId: 0 },
    {
      ...views[1],
      workbookViewId: 0,
      rightToLeft: false,
      showRuler: true,
      showRowColHeaders: true,
      showGridLines: true,
      zoomScale: 100,
      zoomScaleNormal: 100,
    },
  ]);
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

test('worksheet view imports restore defaults and use the active pane selection only', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Paned');
  sheet.views = [
    { state: 'split', xSplit: 2000, ySplit: 3000, topLeftCell: 'G10', activeCell: 'A1' },
  ];
  const bytes = await book.xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes);
  const expected = {
    ...sheet.views[0],
    workbookViewId: 0,
    rightToLeft: false,
    showRuler: true,
    showRowColHeaders: true,
    showGridLines: true,
    zoomScale: 100,
    zoomScaleNormal: 100,
    activePane: 'topLeft',
  };
  assert.deepEqual(copy.getWorksheet().views, [expected]);
  const parts = unzipSync(bytes);
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(parts[path]).replace(
    '<selection activeCell="A1" sqref="A1"/>',
    '<selection pane="topLeft" activeCell="B2"/><selection pane="bottomRight" activeCell="F9"/>',
  );
  parts[path] = strToU8(xml);
  const loaded = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(loaded.getWorksheet().views[0].activeCell, 'B2');
  parts[path] = strToU8(xml.replace('pane="topLeft"', 'pane="topRight"'));
  const other = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(other.getWorksheet().views[0].activeCell, undefined);
});

test('explicit workbook window ids survive a second write and reject invalid ids', async () => {
  const book = new Workbook();
  book.views = [{}, {}];
  const sheet = book.addWorksheet('Second');
  sheet.views = [{ workbookViewId: 1 }];
  for (const id of [-1, 1.2, 4294967296, 'x'])
    assert.throws(() => {
      sheet.views = [{ workbookViewId: id }];
    }, RangeError);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().views[0].workbookViewId, 1);
  assert.match(
    strFromU8(unzipSync(await copy.xlsx.writeBuffer())['xl/worksheets/sheet1.xml']),
    /workbookViewId="1"/,
  );
});

test('object filter endpoints remain editable and are revalidated before export', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Filters');
  const filter = { from: 'D3', to: { row: 7, column: 5 } };
  sheet.autoFilter = filter;
  assert.equal(sheet.autoFilter, filter);
  const snapshot = sheet.model;
  sheet.autoFilter.to.column = 8;
  assert.equal(snapshot.autoFilter.to.column, 5);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().autoFilter, 'D3:H7');
  filter.to.row = 0;
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  sheet.model = snapshot;
  snapshot.autoFilter.to.column = 1;
  assert.equal(sheet.autoFilter.to.column, 5);
  sheet.autoFilter = undefined;
  assert.equal(sheet.autoFilter, undefined);
});

function settingsBook() {
  const book = new Workbook();
  const settings = {
    views: [{ state: 'frozen', xSplit: 1 }],
    autoFilter: { from: { row: 1, column: 1 }, to: { row: 3, column: 2 } },
    pageSetup: {
      orientation: 'landscape',
      margins: { left: 0.2, right: 0.2, top: 0.3, bottom: 0.3, header: 0.1, footer: 0.1 },
    },
    headerFooter: { oddHeader: '&CShared' },
  };
  for (const name of ['One', 'Two']) Object.assign(book.addWorksheet(name), settings);
  Object.assign(book.addWorksheet('Nested'), {
    views: settings.views.slice(),
    autoFilter: { ...settings.autoFilter },
    pageSetup: { ...settings.pageSetup },
    headerFooter: { ...settings.headerFooter },
  });
  Object.assign(book.addWorksheet('Independent'), structuredClone(settings));
  return book;
}

test('shared display and print settings keep links only within the workbook copy', async () => {
  const book = settingsBook();
  const model = book.model;
  const copy = new Workbook();
  copy.model = model;
  for (const sheets of [model.worksheets, copy.worksheets]) {
    const [one, two, nested, independent] = sheets;
    for (const key of ['views', 'autoFilter', 'pageSetup', 'headerFooter']) {
      assert.equal(one[key], two[key], key);
      assert.notEqual(one[key], nested[key], key);
      assert.notEqual(one[key], book.getWorksheet('One')[key], key);
      assert.deepEqual(one[key], independent[key], key);
      assert.notEqual(one[key], independent[key], key);
    }
    assert.equal(one.views[0], nested.views[0]);
    assert.equal(one.autoFilter.from, nested.autoFilter.from);
    assert.equal(one.autoFilter.to, nested.autoFilter.to);
    assert.equal(one.pageSetup.margins, nested.pageSetup.margins);
    assert.equal(one.views[0].topLeftCell, undefined);
    assert.equal(Object.hasOwn(one.pageSetup, 'fitToPage'), false);
  }
  const [one, two, nested, independent] = copy.worksheets;
  nested.views[0].xSplit = 3;
  two.pageSetup.margins.left = 0.8;
  one.autoFilter.to.row = 6;
  two.headerFooter.oddHeader = '&CEdited';
  assert.equal(model.worksheets[0].views[0].xSplit, 1);
  for (const original of [book.getWorksheet('One'), model.worksheets[0], independent]) {
    assert.equal(original.autoFilter.to.row, 3);
    assert.equal(original.pageSetup.margins.left, 0.2);
    assert.equal(original.headerFooter.oddHeader, '&CShared');
  }
  const loaded = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  for (const sheet of loaded.worksheets.slice(0, 3)) {
    assert.equal(sheet.views[0].topLeftCell, 'D1');
    assert.equal(sheet.autoFilter, 'A1:B6');
    assert.equal(sheet.pageSetup.margins.left, 0.8);
    assert.equal(sheet.headerFooter.oddHeader, sheet.name === 'Nested' ? '&CShared' : '&CEdited');
  }
  assert.equal(loaded.getWorksheet('Independent').views[0].topLeftCell, 'B1');
});

test('one workbook capture reads each shared view, filter, header and margin field once', () => {
  const book = settingsBook();
  const sheet = book.getWorksheet('One');
  const reads = [];
  for (const [target, key] of [
    [sheet.views[0], 'xSplit'],
    [sheet.autoFilter.to, 'row'],
    [sheet.pageSetup, 'orientation'],
    [sheet.pageSetup.margins, 'top'],
    [sheet.headerFooter, 'oddHeader'],
  ]) {
    const value = target[key];
    Object.defineProperty(target, key, {
      enumerable: true,
      get() {
        reads.push(key);
        return value;
      },
    });
  }
  for (let pass = 0; pass < 2; pass++) {
    reads.length = 0;
    assert.equal(book.model.worksheets[1].views[0].xSplit, 1);
    assert.deepEqual(reads.sort(), ['oddHeader', 'orientation', 'row', 'top', 'xSplit']);
  }
});

test('invalid shared settings fail capture and restore without replacing existing worksheets', () => {
  const target = new Workbook();
  const held = target.addWorksheet('Held');
  for (const invalidate of [
    (sheet) => (sheet.views[0].xSplit = -1),
    (sheet) => (sheet.autoFilter.to.row = 0),
    (sheet) => (sheet.pageSetup.margins.left = -1),
    (sheet) => (sheet.headerFooter.oddHeader = {}),
  ]) {
    const source = settingsBook();
    const model = source.model;
    invalidate(model.worksheets[1]);
    assert.throws(() => (target.model = model));
    assert.equal(target.getWorksheet('Held'), held);
    invalidate(source.getWorksheet('Two'));
    assert.throws(() => source.model);
  }
});

test('document views keep assigned handles and recompute implicit frozen origins on capture', async () => {
  const book = new Workbook();
  const views = [{ state: 'frozen', ySplit: 1 }];
  const sheet = book.addWorksheet('Live', { views });
  assert.equal(sheet.views, views);
  assert.equal(sheet.views[0], views[0]);
  sheet.views[0].ySplit = 3;
  views[0].activeCell = '$d$4';
  const model = sheet.model;
  assert.deepEqual(model.views, views);
  assert.notEqual(model.views[0], views[0]);
  assert.equal(views[0].topLeftCell, undefined);
  assert.equal(views[0].activeCell, '$d$4');
  views[0].ySplit = 5;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().views[0].topLeftCell, 'A6');
  assert.equal(model.views[0].ySplit, 3);
  sheet.model = model;
  model.views[0].activeCell = 'C2';
  assert.equal(sheet.views[0].activeCell, '$d$4');
  sheet.views[0].ySplit = 6;
  const restored = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(restored.getWorksheet().views[0].activeCell, 'D4');
  assert.equal(restored.getWorksheet().views[0].topLeftCell, 'A7');
  const next = [];
  sheet.views = next;
  sheet.views.push({ state: 'normal', zoomScale: 110 });
  assert.equal(sheet.views, next);
  assert.equal(next[0].zoomScale, 110);
});

test('invalid live edits block capture until repaired, including edits on imported views', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Edits', { views: [{ state: 'normal', zoomScale: 90 }] });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet();
  const views = loaded.views;
  for (const bad of [
    null,
    1,
    [],
    { zoomScale: 401 },
    { state: 'split', xSplit: -1 },
    { showGridLines: 'yes' },
  ]) {
    views.push(bad);
    assert.throws(() => loaded.model);
    await assert.rejects(copy.xlsx.writeBuffer());
    views.pop();
  }
  views[0].zoomScale = 112;
  const saved = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(saved.getWorksheet().views[0].zoomScale, 112);
  assert.equal(sheet.views[0].zoomScale, 90);
});

test('worksheet capture validates the same values that are written', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Stable');
  let reads = 0;
  sheet.views.push({
    get zoomScale() {
      return ++reads === 1 ? 123 : 401;
    },
  });
  const bytes = await book.xlsx.writeBuffer();
  assert.equal(reads, 1);
  assert.equal((await new Workbook().xlsx.load(bytes)).getWorksheet().views[0].zoomScale, 123);
  assert.throws(() => sheet.model, RangeError);
});

test('streaming captures views at creation while retained arrays stay live', async () => {
  const book = new stream.xlsx.WorkbookWriter();
  const views = [{ state: 'frozen', ySplit: 1, tabSelected: true }];
  const sheet = book.addWorksheet('Open', { views });
  assert.equal(sheet.views, views);
  assert.throws(() => {
    sheet.views = [];
  }, TypeError);
  sheet.views[0].ySplit = 2;
  sheet.views[0].tabSelected = false;
  sheet.addRow(['header']).commit();
  sheet.views[0].zoomScale = 999;
  sheet.commit();
  views.length = 0;
  const empty = book.addWorksheet('Empty');
  empty.views.push({ zoomScale: 130 });
  await book.commit();
  const copy = await new Workbook().xlsx.load(book.stream.read());
  assert.equal(copy.getWorksheet('Open').views[0].ySplit, 1);
  assert.equal(copy.getWorksheet('Open').views[0].tabSelected, true);
  assert.equal(copy.getWorksheet('Open').views[0].zoomScale, 100);
  assert.deepEqual(copy.getWorksheet('Empty').views, []);
});

test('worksheet tab selections are independent for each window and model copy', async () => {
  const book = new Workbook();
  book.views = [{ activeTab: 1 }, { activeTab: 0 }];
  const sheet = book.addWorksheet('January', {
    views: [{ tabSelected: true }, { workbookViewId: 1, tabSelected: false }],
  });
  book.addWorksheet('February');
  const model = sheet.model;
  sheet.views[0].tabSelected = false;
  sheet.views[1].tabSelected = true;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    copy.views.map((v) => v.activeTab),
    [1, 0],
  );
  assert.deepEqual(
    copy.getWorksheet().views.map((v) => [v.workbookViewId, v.tabSelected]),
    [
      [0, false],
      [1, true],
    ],
  );
  sheet.model = model;
  assert.deepEqual(
    sheet.views.map((v) => v.tabSelected),
    [true, false],
  );
  delete sheet.views[1].tabSelected;
  const next = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    next.getWorksheet().views.map((v) => v.tabSelected),
    [true, undefined],
  );
  sheet.views[0].tabSelected = 2;
  await assert.rejects(book.xlsx.writeBuffer(), TypeError);
  assert.throws(() => {
    sheet.views = [{ tabSelected: 'true' }];
  }, TypeError);
});

test('frozenSplit imports as frozen with the active selection and scroll position', async () => {
  const book = new Workbook();
  book.addWorksheet('Data', {
    views: [{ state: 'frozen', xSplit: 1, ySplit: 2, topLeftCell: 'C6', activeCell: 'E9' }],
  });
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path])
    .replace('state="frozen"', 'state="frozenSplit"')
    .replace('<selection ', '<selection pane="topLeft" activeCell="A1"/><selection ');
  assert.match(xml, /state="frozenSplit"/);
  const source = (state, selected) => {
    files[path] = strToU8(
      xml
        .replace('frozenSplit', state)
        .replace('<sheetView ', '<sheetView tabSelected="' + selected + '" '),
    );
    return zipSync(files);
  };
  const loaded = await new Workbook().xlsx.load(source('frozenSplit', 'true'));
  const sheet = loaded.getWorksheet();
  const view = sheet.views[0];
  assert.deepEqual(
    [view.state, view.xSplit, view.ySplit, view.topLeftCell, view.activeCell, view.tabSelected],
    ['frozen', 1, 2, 'C6', 'E9', true],
  );
  const saved = strFromU8(unzipSync(await loaded.xlsx.writeBuffer())[path]);
  assert.match(saved, /state="frozen"/);
  assert.match(saved, /tabSelected="1"/);
  const views = async (...input) =>
    (await new Workbook().xlsx.load(source(...input))).getWorksheet().views;
  assert.equal((await views('frozen', 'yes'))[0].tabSelected, false);
  assert.equal((await views('future', 'false')).length, 1);
});

test('zero and omitted pane offsets retain their state and active cell after two saves', async () => {
  const book = new Workbook();
  for (const state of ['frozen', 'split']) {
    for (const explicit of [false, true]) {
      const view = { state, activeCell: 'C5', ...(explicit && { xSplit: 0, ySplit: 0 }) };
      const sheet = book.addWorksheet(state + explicit, { views: [view] });
      assert.deepEqual(sheet.views, [view]);
      sheet.getCell('C5').value = 42;
    }
  }
  let current = book;
  for (let pass = 0; pass < 2; pass++) {
    current = await new Workbook().xlsx.load(await current.xlsx.writeBuffer());
    for (const sheet of current.worksheets) {
      const [view] = sheet.views;
      const frozen = sheet.name.startsWith('frozen');
      assert.equal(view.state, frozen ? 'frozen' : 'split');
      assert.deepEqual([view.xSplit, view.ySplit, view.activeCell], [0, 0, 'C5']);
      assert.ok(Object.hasOwn(view, 'topLeftCell'));
      assert.equal(view.topLeftCell, frozen ? 'A1' : undefined);
      assert.equal(view.activePane, frozen ? undefined : 'topLeft');
      assert.equal(sheet.getCell('C5').value, 42);
    }
  }
});

test('unusable pane offsets fall back to a view without a split', async () => {
  const book = new Workbook();
  book.addWorksheet('Original', { views: [{ state: 'split', xSplit: 10, showGridLines: false }] });
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(parts[path]);
  assert.match(xml, /xSplit="10"/);
  for (const field of ['xSplit=""', 'ySplit="  "', 'xSplit="not-a-number"']) {
    parts[path] = strToU8(xml.replace('xSplit="10"', field));
    const [view] = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet().views;
    assert.equal(view.xSplit || undefined, undefined, field);
    assert.equal(view.showGridLines, false);
  }
});

test('null worksheet options and view lists are unset', async () => {
  const book = new Workbook();
  book.addWorksheet('A', null);
  book.addWorksheet('B', { properties: null, pageSetup: null, headerFooter: null });
  book.addWorksheet('C', { state: null, views: null });
  const [a, b, c] = book.worksheets;
  for (const sheet of [a, b, c]) assert.equal(sheet.state, 'visible');
  assert.equal(b.properties.defaultRowHeight, 15);
  a.state = 'hidden';
  a.state = undefined;
  assert.equal(a.state, 'visible');
  // ExcelJS cannot write a null state.
  assert.throws(() => (a.state = null), RangeError);
  for (const views of [null, undefined]) {
    b.views = views;
    assert.deepEqual(b.views, []);
  }
  c.properties = null;
  assert.equal(c.properties.defaultRowHeight, 15);
  book.views = null;
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(loaded.views, []);
  assert.deepEqual(
    loaded.worksheets.map((sheet) => sheet.state),
    ['visible', 'visible', 'visible'],
  );
  const copy = new Workbook();
  copy.model = book.model;
  assert.deepEqual(copy.views, []);
});
