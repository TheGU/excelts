import assert from 'node:assert/strict';
import test from 'node:test';
import { readStyles, documentStyles, isDateFormat } from '../lib/xlsx/reader/styles.js';
import { Workbook, stream } from '@thegu/excelts';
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

test('formatted cells report the first font of the file and keep it', async () => {
  const theme = '<color theme="1"/><family val="2"/><scheme val="minor"/>';
  for (const [xml, expected] of [
    ['<sz val="10"/><name val="Arial"/>', { size: 10, name: 'Arial' }],
    ['<sz val="10"/><name val="Calibri"/>', { size: 10, name: 'Calibri' }],
    ['<b/><sz val="11"/><name val="Calibri"/>', { bold: true, size: 11, name: 'Calibri' }],
    [
      '<sz val="11"/><color theme="0"/><name val="Calibri"/>',
      { size: 11, color: { theme: 0 }, name: 'Calibri' },
    ],
    [
      `<sz val="11"/>${theme}<name val="Calibri"/>`,
      { size: 11, color: { theme: 1 }, name: 'Calibri', family: 2, scheme: 'minor' },
    ],
    ['<sz val="11"/><name val="Calibri"/>', { size: 11, name: 'Calibri' }],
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

const none = { type: 'pattern', pattern: 'none' };
const solid = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
const rewrite = (bytes, part, edit) => {
  const files = unzipSync(bytes);
  const xml = strFromU8(files[part]);
  const changed = edit(xml);
  assert.notEqual(changed, xml);
  return zipSync({ ...files, [part]: strToU8(changed) });
};
const stylesOf = (bytes) => strFromU8(unzipSync(bytes)['xl/styles.xml']);
const parts = ({ font, fill, border }) => ({ font, fill, border });

/** Number formats alone on a cell, a row and a column, beside an unformatted cell. */
async function numberFormats(defaultFont) {
  const book = new Workbook();
  book.defaultFont = defaultFont;
  const sheet = book.addWorksheet('Data');
  sheet.getColumn(4).numFmt = '0.0';
  sheet.getRow(3).numFmt = '0%';
  sheet.addRow([1, 2, 3]);
  sheet.getCell('A1').numFmt = '0.00';
  sheet.getCell('B1').numFmt = '0.000';
  sheet.getCell('B1').font = { name: 'Georgia', size: 14 };
  return book.xlsx.writeBuffer();
}

test('a loaded format reports the font, fill and border of index 0', async () => {
  for (const font of [
    { name: 'Calibri', size: 11 },
    { name: 'Arial', size: 9 },
  ]) {
    const bytes = await numberFormats(font);
    const book = await new Workbook().xlsx.load(bytes);
    const sheet = book.getWorksheet();
    const expected = { font, fill: none, border: {} };
    for (const target of [sheet.getCell('A1'), sheet.getRow(3), sheet.getColumn(4)]) {
      assert.deepEqual(parts(target), expected);
      assert.deepEqual(parts(target.style), expected);
    }
    // A cell of the row or column created later has them too.
    assert.deepEqual(parts(sheet.getCell('D9')), expected);
    assert.deepEqual(parts(sheet.getCell('A3')), expected);
    assert.equal(sheet.getCell('B1').font.name, 'Georgia');
    assert.deepEqual(sheet.getCell('B1').fill, none);
    assert.deepEqual(parts(sheet.getCell('C1')), {
      font: undefined,
      fill: undefined,
      border: undefined,
    });
    const model = structuredClone(book.model);
    assert.deepEqual(parts(model.worksheets[0].rows[0].cells[0].style), expected);
    const copy = new Workbook();
    copy.model = model;
    // The defaults add no record, whether or not a caller has read them.
    for (const other of [book, copy, await new Workbook().xlsx.load(bytes)])
      assert.equal(stylesOf(await other.xlsx.writeBuffer()), stylesOf(bytes));

    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles: 'cache' });
    for await (const streamed of reader)
      for await (const row of streamed) {
        if (row.number !== 1) continue;
        assert.deepEqual(parts(row.getCell(1)), expected);
        assert.deepEqual(row.getCell(2).fill, none);
        assert.equal(row.getCell(3).font, undefined);
      }
  }
});

test('an edit of the font of index 0 reaches formatted cells but not the workbook default', async () => {
  const font = { name: 'Arial', size: 9 };
  const load = async () => new Workbook().xlsx.load(await numberFormats(font));
  const book = await load();
  const sheet = book.getWorksheet();
  sheet.getCell('A1').fill = solid;
  sheet.getCell('A1').font = { name: 'Courier New', size: 9 };
  assert.deepEqual(sheet.getCell('B1').fill, none);
  assert.deepEqual(sheet.getRow(3).font, font);
  assert.deepEqual(sheet.getColumn(4).font, font);
  const other = await load();
  const shared = other.getWorksheet();
  // As for any other index, formats with one component share its record.
  assert.equal(shared.getCell('A1').font, shared.getColumn(4).font);
  shared.getCell('A1').font.size = 20;
  assert.equal(shared.getCell('D9').font.size, 20);
  assert.deepEqual(other.defaultFont, font);
  const again = await new Workbook().xlsx.load(await other.xlsx.writeBuffer());
  assert.equal(again.getWorksheet().getCell('A1').font.size, 20);
  assert.equal(again.getWorksheet().getCell('C1').font, undefined);
  assert.deepEqual(again.defaultFont, font);
});

test('index 0 draws no fill, whatever its record holds', async () => {
  // Applications reserve the first two fills. A saved copy must not start to show this one.
  const bytes = rewrite(await numberFormats(), 'xl/styles.xml', (xml) =>
    xml.replace(/patternType="none"/, 'patternType="solid"'),
  );
  const book = await new Workbook().xlsx.load(bytes);
  assert.deepEqual(book.getWorksheet().getCell('A1').fill, none);
  assert.doesNotMatch(stylesOf(await book.xlsx.writeBuffer()), /patternType="solid"/);
});

test('a blank cell without a fill stays blank in a filled column', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getColumn(2).fill = solid;
  sheet.getCell('B3').fill = none;
  sheet.getCell('A5').value = 1;
  let bytes = await book.xlsx.writeBuffer();
  for (let i = 0; i < 3; i++) {
    const cells = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.match(cells, /<c r="B3" s="[1-9]"\/>/);
    const loaded = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(loaded.getWorksheet().getCell('B3').fill, none);
    assert.deepEqual(loaded.getWorksheet().getCell('B4').fill, solid);
    const saved = await loaded.xlsx.writeBuffer();
    assert.equal(stylesOf(saved), stylesOf(bytes));
    bytes = saved;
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
