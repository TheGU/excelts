import assert from 'node:assert/strict';
import test from 'node:test';
import { readStyles, documentStyles, isDateFormat } from '../lib/xlsx/reader/styles.js';
import { Workbook, stream } from 'excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Readable } from 'node:stream';

const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const node = (name, attrs = {}, children = [], text = '') => ({
  name,
  uri: ns,
  attrs,
  children,
  text,
});
const empty = (name) => node(name);

function fixture() {
  return node('styleSheet', {}, [
    node('numFmts', {}, [node('numFmt', { numFmtId: '164', formatCode: 'yyyy-mm-dd hh:mm' })]),
    node('fonts', {}, [
      node('font'),
      node('font', {}, [
        node('b'),
        node('sz', { val: '12' }),
        node('name', { val: 'Arial' }),
        node('color', { rgb: 'FF123456' }),
      ]),
    ]),
    node('fills', {}, [
      node('fill', {}, [node('patternFill', { patternType: 'none' })]),
      node('fill', {}, [
        node('patternFill', { patternType: 'solid' }, [node('fgColor', { rgb: 'FFFF0000' })]),
      ]),
    ]),
    node('cellXfs', {}, [
      node('xf'),
      node('xf', { numFmtId: '14' }),
      node('xf', { numFmtId: '164', fontId: '1', fillId: '1' }, [
        node('alignment', { horizontal: 'center', vertical: 'center', wrapText: '1' }),
      ]),
    ]),
  ]);
}

test('reads builtin/custom number formats and supported style fields', () => {
  const styles = readStyles(fixture());
  assert.equal(styles[1].numFmt, 'mm-dd-yy');
  assert.equal(styles[2].numFmt, 'yyyy-mm-dd hh:mm');
  assert.deepEqual(styles[2].font, {
    name: 'Arial',
    size: 12,
    bold: true,
    color: { argb: 'FF123456' },
  });
  assert.deepEqual(styles[2].fill, {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFF0000' },
  });
  assert.deepEqual(styles[2].alignment, {
    horizontal: 'center',
    vertical: 'middle',
    wrapText: true,
  });
  assert.ok(Object.isFrozen(styles[2]));
});

test('identifies dates and ignores dangling component references', () => {
  assert.equal(isDateFormat('mm-dd-yy'), true);
  assert.equal(isDateFormat('0.00%'), false);
  const bad = fixture();
  bad.children.find((item) => item.name === 'cellXfs').children[1].attrs.fontId = '9';
  assert.equal(readStyles(bad)[1].font, undefined);
  assert.equal(readStyles(bad).length, readStyles(fixture()).length);
});

test('component sharing follows indexes rather than equal contents across formats', () => {
  const root = fixture();
  const fonts = root.children.find((entry) => entry.name === 'fonts').children;
  fonts.push(structuredClone(fonts[1]));
  const records = root.children.find((entry) => entry.name === 'cellXfs').children;
  records.push(node('xf', { fontId: '2', fillId: '1' }));
  const views = documentStyles(root).styles;
  const a = views[2].view,
    b = views[3].view;
  assert.deepEqual(a.font, b.font);
  assert.notEqual(a.font, b.font);
  assert.equal(a.fill, b.fill);
  a.font.bold = false;
  assert.equal(b.font.bold, true);
});

async function withFirstFont(font) {
  const source = new Workbook();
  const sheet = source.addWorksheet('Data');
  sheet.getCell('A1').value = 1;
  sheet.getCell('A1').numFmt = '0.00';
  sheet.getCell('B1').value = 2;
  const files = unzipSync(await source.xlsx.writeBuffer());
  const path = 'xl/styles.xml';
  const xml = strFromU8(files[path]);
  const changed = xml.replace(/(<fonts[^>]*>)<font>[\s\S]*?<\/font>/, `$1<font>${font}</font>`);
  assert.notEqual(changed, xml);
  files[path] = strToU8(changed);
  return zipSync(files);
}

async function streamedFont(bytes) {
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), {
    styles: 'cache',
    worksheets: 'emit',
  });
  let font;
  for await (const sheet of reader) for await (const row of sheet) font = row.getCell(1).font;
  return font;
}

test('formatted cells keep the first font of the file unless it is the written default', async () => {
  const theme = '<color theme="1"/><family val="2"/><scheme val="minor"/>';
  for (const [xml, expected] of [
    ['<sz val="10"/><name val="Arial"/>', { size: 10, name: 'Arial' }],
    ['<sz val="10"/><name val="Calibri"/>', { size: 10, name: 'Calibri' }],
    ['<b/><sz val="11"/><name val="Calibri"/>', { bold: true, size: 11, name: 'Calibri' }],
    [
      '<sz val="11"/><color theme="0"/><name val="Calibri"/>',
      { size: 11, color: { theme: 0 }, name: 'Calibri' },
    ],
    [`<sz val="11"/>${theme}<name val="Calibri"/>`, undefined],
    ['<sz val="11"/><name val="Calibri"/>', undefined],
  ]) {
    const bytes = await withFirstFont(xml);
    const book = await new Workbook().xlsx.load(bytes);
    const sheet = book.getWorksheet();
    assert.deepEqual(sheet.getCell('A1').font, expected, xml);
    assert.equal(sheet.getCell('B1').font, undefined, xml);
    assert.deepEqual(await streamedFont(bytes), expected, xml);
    const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.deepEqual(copy.getWorksheet().getCell('A1').font, expected, xml);
  }
});

test('formats without their own font share the first font component', () => {
  const root = fixture();
  root.children.find((entry) => entry.name === 'fonts').children[0] = node('font', {}, [
    node('name', { val: 'Arial' }),
  ]);
  const views = documentStyles(root).styles;
  assert.equal(views[1].view.font, views[0].view.font);
  assert.deepEqual(views[1].view.font, { name: 'Arial' });
});
