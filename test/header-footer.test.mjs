import assert from 'node:assert/strict';
import test from 'node:test';
import { headerFooterXml, readHeaderFooter } from '../dist/xlsx/header-footer.js';
import { parseXml } from '../dist/xlsx/reader/xml.js';
import { Budget } from '../dist/xlsx/reader/budget.js';
const parse = (xml) => parseXml(new TextEncoder().encode(xml), new Budget());

test('header and footer settings serialize and read back', () => {
  const input = {
    differentFirst: true,
    differentOddEven: true,
    firstHeader: '&< _x0041_',
    firstFooter: null,
    evenHeader: 'Even',
    evenFooter: 'E&F',
    oddHeader: 'Odd',
    oddFooter: 'Page &P',
  };
  const parsed = parse(`<root>${headerFooterXml(input)}</root>`);
  assert.deepEqual(readHeaderFooter(parsed.children[0]), {
    differentFirst: true,
    differentOddEven: true,
    firstHeader: '&< _x0041_',
    evenHeader: 'Even',
    evenFooter: 'E&F',
    oddHeader: 'Odd',
    oddFooter: 'Page &P',
  });
});

test('empty settings omit headerFooter and empty elements read as empty strings', () => {
  assert.equal(headerFooterXml({}), '');
  const node = parse(
    '<headerFooter><oddHeader/><oddFooter>_x005F_x0041_</oddFooter></headerFooter>',
  );
  assert.deepEqual(readHeaderFooter(node), { oddHeader: '', oddFooter: '_x0041_' });
});
