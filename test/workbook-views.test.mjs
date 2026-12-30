import { Workbook, stream } from '@thegu/excelts';
import test from 'node:test';
import assert from 'node:assert/strict';
import { bookViewsXml, calcXml, readBookViews, readCalc } from '../lib/xlsx/workbook-views.js';
const node = (name, attrs = {}, children = []) => ({ name, uri: 'u', attrs, children, text: '' });
test('omits an empty list and serializes explicit workbook windows', () => {
  assert.equal(bookViewsXml([]), '');
  assert.equal(
    bookViewsXml([
      { x: 1, y: 2, width: 800, height: 600, firstSheet: 0, activeTab: 1, visibility: 'hidden' },
    ]),
    '<bookViews><workbookView xWindow="1" yWindow="2" windowWidth="800" windowHeight="600" firstSheet="0" activeTab="1" visibility="hidden"/></bookViews>',
  );
});
test('reads view attributes and calculation default', () => {
  const w = node('workbook', {}, [
    node('bookViews', {}, [
      node('workbookView', { xWindow: '3', activeTab: '2', visibility: 'veryHidden', junk: 'x' }),
    ]),
    node('calcPr', { fullCalcOnLoad: '0' }),
  ]);
  assert.deepEqual(readBookViews(w), [
    { x: 3, y: 0, width: 25000, height: 10000, activeTab: 2, visibility: 'veryHidden' },
  ]);
  assert.deepEqual(readCalc(w), { fullCalcOnLoad: false });
  assert.deepEqual(readCalc(node('workbook')), { fullCalcOnLoad: true });
  assert.equal(calcXml({ fullCalcOnLoad: true }), '<calcPr fullCalcOnLoad="1"/>');
});

test('defaults missing and zero dimensions on write and keeps tab zero', () => {
  const expected =
    '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="12000" windowHeight="24000" activeTab="0"/></bookViews>';
  assert.equal(bookViewsXml([{ activeTab: 0 }]), expected);
  assert.equal(
    bookViewsXml([{ activeTab: 0, width: 0, height: 0, visibility: 'visible' }]),
    expected,
  );
  assert.throws(() => bookViewsXml([{ width: NaN }]), RangeError);
});
test('applies read defaults to missing attributes only', () => {
  assert.deepEqual(readBookViews(node('workbook')), []);
  const w = node('workbook', {}, [
    node('bookViews', {}, [node('workbookView', { windowWidth: '0', yWindow: '-1' })]),
  ]);
  assert.deepEqual(readBookViews(w), [
    { x: 0, y: -1, width: 0, height: 10000, visibility: 'visible' },
  ]);
});

test('document and streaming window settings are captured once from the supported getters', async () => {
  for (const streaming of [false, true]) {
    const book = streaming ? new stream.xlsx.WorkbookWriter() : new Workbook();
    book.addWorksheet('Window').addRow([1]);
    const reads = new Map();
    const settings = {
      x: -1,
      y: 100,
      width: 600,
      height: 400,
      activeTab: 0,
      firstSheet: 0,
      visibility: 'hidden',
    };
    const input = {};
    for (const [key, value] of Object.entries(settings)) {
      Object.defineProperty(input, key, {
        enumerable: true,
        get() {
          reads.set(key, (reads.get(key) ?? 0) + 1);
          return reads.get(key) === 1 ? value : key === 'visibility' ? 'visible' : 2;
        },
      });
    }
    Object.defineProperty(input, 'extra', {
      enumerable: true,
      get() {
        throw new Error('Unrelated field');
      },
    });
    book.views = [input];
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    const copy = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(copy.views, [settings]);
    for (const key of Object.keys(settings)) assert.equal(reads.get(key), 1);
  }
});

test('repeated window records stay linked inside a workbook copy and read getters once', async () => {
  const book = new Workbook();
  book.addWorksheet('One');
  book.addWorksheet('Two');
  let reads = 0;
  const view = {
    x: 10,
    get activeTab() {
      reads++;
      return 0;
    },
  };
  book.views = [view, view, { x: 10, activeTab: 0 }];
  const snapshot = book.model;
  assert.equal(reads, 1);
  assert.equal(snapshot.views[0], snapshot.views[1]);
  assert.notEqual(snapshot.views[0], snapshot.views[2]);
  assert.notEqual(snapshot.views[0], view);
  const copy = new Workbook();
  copy.model = snapshot;
  copy.views[0].activeTab = 1;
  assert.equal(copy.views[0], copy.views[1]);
  assert.deepEqual(
    copy.views.map((v) => v.activeTab),
    [1, 1, 0],
  );
  assert.equal(snapshot.views[1].activeTab, 0);
  assert.equal(book.views[1].activeTab, 0);
  const saved = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.deepEqual(
    saved.views.map((v) => v.activeTab),
    [1, 1, 0],
  );
  const old = copy.views;
  snapshot.views[2].width = -1;
  assert.throws(() => {
    copy.model = snapshot;
  }, /window/);
  assert.equal(copy.views, old);
});

test('workbook models copy inherited window settings and validate edits before capture', async () => {
  const book = new Workbook();
  book.addWorksheet('Sheet');
  class WindowView {
    get x() {
      return -40;
    }
    get visibility() {
      return 'veryHidden';
    }
  }
  book.views = [new WindowView()];
  const model = book.model;
  assert.deepEqual(model.views, [{ x: -40, visibility: 'veryHidden' }]);
  const copy = new Workbook();
  copy.model = model;
  model.views[0].x = 42;
  assert.equal(copy.views[0].x, -40);
  for (const invalid of ['other', '', 0, null]) {
    copy.views[0].visibility = invalid;
    assert.throws(() => copy.model, /visibility/);
    await assert.rejects(copy.xlsx.writeBuffer(), /visibility/);
    assert.throws(() => {
      book.model = { ...model, views: [{ visibility: invalid }] };
    }, /visibility/);
    assert.equal(book.views[0].visibility, 'veryHidden');
  }
  copy.views[0].visibility = 'visible';
  assert.equal(
    (await new Workbook().xlsx.load(await copy.xlsx.writeBuffer())).views[0].visibility,
    'visible',
  );
});

test('a loose full calculation flag is written as a flag', () => {
  for (const value of [null, undefined, 0, false])
    assert.equal(calcXml({ fullCalcOnLoad: value }), '<calcPr fullCalcOnLoad="0"/>');
  assert.equal(calcXml({ fullCalcOnLoad: 1 }), '<calcPr fullCalcOnLoad="1"/>');
  assert.throws(() => calcXml({ fullCalcOnLoad: 'yes' }), TypeError);
  assert.equal(bookViewsXml(null), '');
});

test('workbook models keep a loose full calculation flag', () => {
  const book = new Workbook();
  book.addWorksheet();
  for (const [value, expected] of [
    [null, false],
    [0, false],
    [1, true],
  ]) {
    book.calcProperties.fullCalcOnLoad = value;
    const copy = new Workbook();
    copy.model = book.model;
    assert.equal(copy.calcProperties.fullCalcOnLoad, expected);
  }
});
