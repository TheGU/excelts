import test from 'node:test';
import assert from 'node:assert/strict';
import { officeTheme } from '../dist/xlsx/office-theme.js';
import { modelTheme } from '../dist/xlsx/theme.js';

test('generated Office theme matches the ExcelJS palette, fonts and style lists', () => {
  assert.deepEqual(modelTheme({ theme1: officeTheme }), { theme1: officeTheme });
  for (const [slot, color] of Object.entries({
    dk2: '1F497D',
    lt2: 'EEECE1',
    accent1: '4F81BD',
    accent2: 'C0504D',
    accent3: '9BBB59',
    accent4: '8064A2',
    accent5: '4BACC6',
    accent6: 'F79646',
    hlink: '0000FF',
    folHlink: '800080',
  })) {
    assert.match(officeTheme, new RegExp(`<a:${slot}><a:srgbClr val="${color}"/></a:${slot}>`));
  }
  assert.match(
    officeTheme,
    /<a:majorFont><a:latin typeface="Cambria"\/><a:ea typeface=""\/><a:cs typeface=""\/>/,
  );
  assert.match(
    officeTheme,
    /<a:minorFont><a:latin typeface="Calibri"\/><a:ea typeface=""\/><a:cs typeface=""\/>/,
  );
  assert.match(officeTheme, /<a:font script="Jpan" typeface="ＭＳ Ｐゴシック"\/>/);
  assert.match(
    officeTheme,
    /<a:majorFont>.*?<a:font script="Khmr" typeface="MoolBoran"\/>.*?<\/a:majorFont>/,
  );
  assert.match(
    officeTheme,
    /<a:minorFont>.*?<a:font script="Khmr" typeface="DaunPenh"\/>.*?<\/a:minorFont>/,
  );
  assert.match(officeTheme, /<a:font script="Arab" typeface="Arial"\/>/);
  for (const [list, item] of [
    ['fillStyleLst', 'solidFill|gradFill'],
    ['lnStyleLst', 'ln'],
    ['effectStyleLst', 'effectStyle'],
    ['bgFillStyleLst', 'solidFill|gradFill'],
  ]) {
    const body = officeTheme.match(new RegExp(`<a:${list}>(.*?)</a:${list}>`))?.[1] ?? '';
    assert.equal((body.match(new RegExp(`<a:(?:${item})\\b`, 'g')) ?? []).length, 3, list);
  }
});
