import test from 'node:test';
import assert from 'node:assert/strict';
import { bookViewsXml, calcXml, readBookViews, readCalc } from '../dist/xlsx/workbook-views.js';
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
