import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { Budget } from '../lib/xlsx/reader/budget.js';
import { styleSection, xmlDecoder } from '../lib/xlsx/reader/xml.js';

const source =
  '<root a="1\r\n2\r3\n4\t5" b="&#13;&#10;&#9;"\r\n  c="x">one\r\ntwo\rthree\n\rfour&#13;\nfive' +
  '<![CDATA[\r\n]]>\r\n</root>';

function read(chunks) {
  const decoder = xmlDecoder(new Budget());
  for (const chunk of chunks) decoder.write(strToU8(chunk));
  return decoder.finish();
}

test('literal line endings become LF while character references keep CR at every chunk split', () => {
  for (let i = 0; i <= source.length; i++) {
    const root = read([source.slice(0, i), '', source.slice(i)]);
    assert.deepEqual({ ...root.attrs }, { a: '1 2 3 4 5', b: '\r\n\t', c: 'x' }, 'split ' + i);
    assert.equal(root.text, 'one\ntwo\nthree\n\nfour\r\nfive\n\n', 'split ' + i);
  }
  assert.equal(read([...source]).text, read([source]).text);
});

test('style section offsets address the normalized text', () => {
  const xml =
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\r\n' +
    '<dxfs\r\n count="1"><dxf/>\r\n</dxfs>\r\n</styleSheet>';
  const node = read([...xml]).children[0];
  const { start, openEnd, end } = styleSection(node);
  const text = xml.replaceAll('\r\n', '\n');
  assert.equal(text.slice(start, openEnd), '<dxfs\n count="1">');
  assert.equal(text.slice(start, end), '<dxfs\n count="1"><dxf/>\n</dxfs>');
});

test('workbooks load LF for literal line endings and retain escaped carriage returns', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Text');
  sheet.getCell('A1').value = 'plain';
  sheet.getCell('A2').value = { formula: 'B1', result: 'cached' };
  sheet.getCell('A3').value = 'a\r\nb\rc\td';
  sheet.getCell('A3').numFmt = '0"\t\r\n"';
  const files = unzipSync(await book.xlsx.writeBuffer());
  const change = (path, from, to) => {
    const xml = strFromU8(files[path]);
    assert.ok(xml.includes(from));
    files[path] = strToU8(xml.replace(from, to));
  };
  change('xl/sharedStrings.xml', 'plain', 'one\r\ntwo\rthree_x000D_&#13;');
  change('xl/worksheets/sheet1.xml', 'cached', 'up\r\ndown');
  const loaded = await new Workbook().xlsx.load(zipSync(files));
  const copy = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  for (const item of [loaded, copy]) {
    const text = item.getWorksheet();
    assert.equal(text.getCell('A1').value, 'one\ntwo\nthree\r\r');
    assert.equal(text.getCell('A2').result, 'up\ndown');
    assert.equal(text.getCell('A3').value, 'a\r\nb\rc\td');
    assert.equal(text.getCell('A3').numFmt, '0"\t\r\n"');
  }
});
