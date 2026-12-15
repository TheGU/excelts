import test from 'node:test';
import assert from 'node:assert/strict';
import { bookViewsXml, calcXml, readBookViews, readCalc } from '../dist/xlsx/workbook-views.js';
const node = (name, attrs = {}, children = []) => ({ name, uri: 'u', attrs, children, text: '' });
test('serializes workbook windows and empty default', () => {
  assert.equal(bookViewsXml([]), '<bookViews><workbookView/></bookViews>');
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
  assert.deepEqual(readBookViews(w), [{ x: 3, activeTab: 2, visibility: 'veryHidden' }]);
  assert.deepEqual(readCalc(w), { fullCalcOnLoad: false });
  assert.deepEqual(readCalc(node('workbook')), { fullCalcOnLoad: true });
  assert.equal(calcXml({ fullCalcOnLoad: true }), '<calcPr fullCalcOnLoad="1"/>');
});
