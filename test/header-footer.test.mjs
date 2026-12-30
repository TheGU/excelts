import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { headerFooterXml, readHeaderFooter } from '../lib/xlsx/header-footer.js';
import { parseXml } from '../lib/xlsx/reader/xml.js';
import { Budget } from '../lib/xlsx/reader/budget.js';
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
  // ExcelJS writes only strings and reads a zero flag as unset.
  assert.equal(headerFooterXml({ differentFirst: 0, oddHeader: false, oddFooter: 5 }), '');
  assert.throws(() => headerFooterXml({ differentFirst: 'yes' }), TypeError);
  assert.throws(() => headerFooterXml({ oddHeader: {} }), TypeError);
});

test('creation copies header settings and later assignments stay live until capture', async () => {
  const book = new Workbook();
  const initial = { oddHeader: 'Original' };
  const sheet = book.addWorksheet('Page', { headerFooter: initial });
  initial.oddHeader = 'Unrelated';
  assert.equal(sheet.headerFooter.oddHeader, 'Original');
  const settings = { oddHeader: 'Shared', oddFooter: 'Before' };
  sheet.headerFooter = settings;
  const other = book.addWorksheet('Other');
  other.headerFooter = settings;
  assert.equal(settings, sheet.headerFooter);
  const model = sheet.model;
  settings.oddFooter = '&CUpdated';
  assert.equal(other.headerFooter.oddFooter, '&CUpdated');
  assert.equal(model.headerFooter.oddFooter, 'Before');
  other.headerFooter = { oddHeader: 'Separate' };
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet('Page').headerFooter, settings);
  assert.deepEqual(copy.getWorksheet('Other').headerFooter, { oddHeader: 'Separate' });
});

test('header and footer capture reads supported getters once and rejects invalid edits until repaired', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Page');
  let reads = 0;
  class Settings {
    get oddHeader() {
      return 'Version ' + ++reads;
    }
  }
  const settings = new Settings();
  Object.defineProperty(settings, 'ignored', {
    enumerable: true,
    get() {
      throw new Error('Unsupported property');
    },
  });
  sheet.headerFooter = settings;
  assert.deepEqual(sheet.model.headerFooter, { oddHeader: 'Version 1' });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().headerFooter.oddHeader, 'Version 2');
  assert.equal(reads, 2);
  for (const [key, bad] of [
    ['oddFooter', {}],
    ['differentFirst', 'yes'],
    ['firstHeader', 'x'.repeat(32768)],
  ]) {
    settings[key] = bad;
    assert.throws(() => sheet.model);
    await assert.rejects(book.xlsx.writeBuffer());
    delete settings[key];
  }
  settings.oddFooter = '&P';
  assert.equal(
    (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet().headerFooter
      .oddFooter,
    '&P',
  );
});
