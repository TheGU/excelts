import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';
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

test('new worksheets own complete header and footer defaults and import sparse values', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Options', { headerFooter: { firstHeader: 'Title' } });
  const blank = book.addWorksheet('Blank');
  const defaults = {
    differentFirst: false,
    differentOddEven: false,
    oddHeader: null,
    oddFooter: null,
    evenHeader: null,
    evenFooter: null,
    firstHeader: null,
    firstFooter: null,
  };
  assert.deepEqual(sheet.headerFooter, { ...defaults, firstHeader: 'Title' });
  sheet.headerFooter.oddFooter = '&P';
  assert.deepEqual(blank.headerFooter, defaults);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet('Options').headerFooter, {
    firstHeader: 'Title',
    oddFooter: '&P',
  });
  assert.deepEqual(copy.getWorksheet('Blank').headerFooter, {});
  copy.getWorksheet('Blank').headerFooter.oddHeader = 'Updated';
  assert.equal(copy.getWorksheet('Blank').headerFooter.oddHeader, 'Updated');
});

test('false flags and cleared text leave no empty header or footer records', () => {
  assert.equal(
    headerFooterXml({ differentFirst: false, differentOddEven: false, oddFooter: '' }),
    '',
  );
  assert.equal(
    headerFooterXml({ differentFirst: false, oddHeader: 'Hello' }),
    '<headerFooter><oddHeader>Hello</oddHeader></headerFooter>',
  );
  assert.throws(() => headerFooterXml({ differentFirst: 0 }), TypeError);
  assert.throws(() => headerFooterXml({ oddHeader: false }), TypeError);
});
