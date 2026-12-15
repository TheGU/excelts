import test from 'node:test';
import assert from 'node:assert/strict';
import { fontProperties, readFont } from '../dist/xlsx/font.js';
import { parseXml } from '../dist/xlsx/reader/xml.js';
import { Budget } from '../dist/xlsx/reader/budget.js';

function parse(input) {
  return parseXml(new TextEncoder().encode(input), new Budget());
}
test('font and rich run names retain literal escapes, zero charset, underline and baseline choices', () => {
  for (const underline of [
    true,
    'double',
    'single',
    'none',
    'doubleAccounting',
    'singleAccounting',
  ]) {
    const font = {
      name: 'A&_x0041_',
      size: 12,
      charset: 0,
      family: 2,
      vertAlign: 'subscript',
      underline,
      color: { theme: 0 },
    };
    const rich = fontProperties(font, true);
    assert.deepEqual(readFont(parse('<rPr>' + rich + '</rPr>'), true), font);
    assert.match(rich, /<rFont /);
  }
  assert.deepEqual(
    readFont(
      parse('<font><b val="0"/><i val="false"/><u val="0"/><vertAlign val="baseline"/></font>'),
    ),
    { bold: false, italic: false, underline: false },
  );
});
