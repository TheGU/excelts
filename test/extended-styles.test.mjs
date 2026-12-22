import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const stops = [
  { position: 0, color: { argb: 'FF112233' } },
  { position: 1, color: { theme: 3, tint: 0.25 } },
];
const extended = {
  font: {
    name: 'Aptos',
    size: 14,
    bold: true,
    italic: true,
    underline: 'double',
    vertAlign: 'superscript',
    family: 2,
    scheme: 'major',
    charset: 1,
    strike: true,
    outline: true,
    color: { theme: 4, tint: -0.25 },
  },
  alignment: {
    horizontal: 'distributed',
    vertical: 'justify',
    readingOrder: 'rtl',
    textRotation: -45,
    shrinkToFit: true,
    indent: 2,
  },
  border: {
    left: { style: 'mediumDashDot', color: { indexed: 4 } },
    diagonal: { style: 'thin', up: true, down: true, color: { theme: 1 } },
  },
  fill: { type: 'gradient', gradient: 'path', center: { left: 0.15, top: 0.35 }, stops },
  protection: { locked: false, hidden: true },
};

test('extended styles survive the style table and rich text runs', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const c = s.getCell('B2');
  c.value = { richText: [{ text: 'Title', font: extended.font }] };
  c.style = extended;
  s.getCell('C2').style = extended;
  assert.ok(Object.isFrozen(c.border.diagonal.color));
  assert.ok(Object.isFrozen(c.fill.stops[0].color));
  const bytes = await w.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/styles.xml']);
  assert.match(xml, /<borders count="2">/);
  assert.match(xml, /<cellXfs count="2">/);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet().getCell('B2');
  for (const [key, value] of Object.entries(extended)) assert.deepEqual(copy[key], value, key);
  assert.deepEqual(copy.value.richText[0].font, extended.font);
});
test('axis defaults cover borders and cell protection, pattern and angle fills, vertical text', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.getRow(3).border = { top: { style: 'double', color: { argb: 'FFAABBCC' } } };
  s.getColumn(3).protection = { locked: false };
  const c = s.getCell('C3');
  c.alignment = { textRotation: 'vertical', readingOrder: 'ltr', horizontal: 'centerContinuous' };
  c.fill = {
    type: 'pattern',
    pattern: 'darkTrellis',
    fgColor: { theme: 2 },
    bgColor: { indexed: 3 },
  };
  s.getCell('B2').fill = { type: 'gradient', gradient: 'angle', degree: 120, stops };
  const copy = (await new Workbook().xlsx.load(await w.xlsx.writeBuffer())).getWorksheet();
  const cell = copy.getCell('C3');
  for (const field of ['fill', 'alignment', 'border', 'protection'])
    assert.deepEqual(cell[field], c[field]);
  assert.deepEqual(copy.getCell('B2').fill, s.getCell('B2').fill);
  assert.deepEqual(copy.getRow(3).border, c.border);
  assert.deepEqual(copy.getColumn(3).protection, c.protection);
});
test('invalid style data cannot replace a previously assigned style', () => {
  const c = new Workbook().addWorksheet().getCell('A1');
  c.style = extended;
  const prior = c.style;
  for (const style of [
    { border: { top: { style: 'unknown' } } },
    { font: { color: { theme: 12 } } },
    { font: { underline: 'bad' } },
    { alignment: { indent: -1 } },
    { alignment: { textRotation: 91 } },
    { protection: { hidden: 1 } },
    {
      fill: {
        type: 'gradient',
        gradient: 'angle',
        degree: 90,
        stops: [{ position: -1, color: { theme: 1 } }],
      },
    },
  ]) {
    assert.throws(() => {
      c.style = style;
    });
    assert.equal(c.style, prior);
  }
});

test('all pattern and border names round-trip through the shared style table', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const patterns = [
    'none',
    'solid',
    'darkVertical',
    'darkHorizontal',
    'darkGrid',
    'darkTrellis',
    'darkDown',
    'darkUp',
    'lightVertical',
    'lightHorizontal',
    'lightGrid',
    'lightTrellis',
    'lightDown',
    'lightUp',
    'darkGray',
    'mediumGray',
    'lightGray',
    'gray125',
    'gray0625',
  ];
  const borders = [
    'thin',
    'dotted',
    'hair',
    'medium',
    'double',
    'thick',
    'dashed',
    'dashDot',
    'dashDotDot',
    'slantDashDot',
    'mediumDashed',
    'mediumDashDotDot',
    'mediumDashDot',
  ];
  for (const [i, pattern] of patterns.entries()) {
    const cell = s.getCell(i + 1, 1);
    cell.fill = { type: 'pattern', pattern, fgColor: { theme: 0 } };
    if (borders[i]) cell.border = { right: { style: borders[i] } };
  }
  const sheet = (await new Workbook().xlsx.load(await w.xlsx.writeBuffer())).getWorksheet();
  for (const [i, pattern] of patterns.entries()) {
    const cell = sheet.getCell(i + 1, 1);
    assert.equal(cell.fill.pattern, pattern);
    assert.equal(cell.border?.right.style, borders[i]);
  }
});

test('path gradients preserve asymmetric centers through frozen snapshots and model transfers', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Colors');
  const first = { left: 0.2, top: 0.3, right: 0, bottom: 0.5 };
  const second = { left: 0.2, top: 0.3, right: 0.7, bottom: 0 };
  const mutable = { ...first };
  sheet.getCell('A1').fill = { ...extended.fill, center: mutable };
  sheet.getCell('B1').fill = { ...extended.fill, center: second };
  mutable.right = 0.8;
  const modelBook = new Workbook();
  modelBook.model = book.model;
  const copy = await new Workbook().xlsx.load(await modelBook.xlsx.writeBuffer());
  for (const s of [sheet, modelBook.getWorksheet(), copy.getWorksheet()]) {
    assert.deepEqual(s.getCell('A1').fill.center, first);
    assert.deepEqual(s.getCell('B1').fill.center, second);
    assert.ok(Object.isFrozen(s.getCell('B1').fill.center));
  }
});

test('invalid path bounds cannot replace a valid gradient', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  cell.fill = extended.fill;
  const before = cell.fill;
  for (const key of ['left', 'top', 'right', 'bottom']) {
    for (const bad of [-0.1, 1.1, Infinity, NaN, null, '0.5']) {
      assert.throws(() => {
        cell.fill = { ...extended.fill, center: { ...extended.fill.center, [key]: bad } };
      }, RangeError);
      assert.equal(cell.fill, before);
    }
  }
});

test('invalid imported gradient edges cannot replace an existing workbook', async () => {
  const source = new Workbook();
  source.addWorksheet().getCell('A1').fill = extended.fill;
  const files = unzipSync(await source.xlsx.writeBuffer());
  const xml = strFromU8(files['xl/styles.xml']);
  const target = new Workbook(),
    keep = target.addWorksheet('Keep');
  for (const bad of ['right="-0.2"', 'bottom="1.2"', 'right="NaN"', 'bottom=""']) {
    const key = bad.split('=')[0];
    const updated = xml.replace(new RegExp(key + '="[^"]*"'), bad);
    assert.notEqual(updated, xml);
    files['xl/styles.xml'] = strToU8(updated);
    await assert.rejects(target.xlsx.load(zipSync(files)));
    assert.equal(target.getWorksheet(), keep);
  }
});

test('six-digit RGB input matches XLSX import and shares the opaque ARGB style', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Colors');
  const solid = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
  const coral = solid('f08080');
  sheet.getCell('A1').fill = coral;
  sheet.getCell('B1').fill = solid('FFF08080');
  sheet.getCell('C1').fill = solid('00F08080');
  assert.equal(coral.fgColor.argb, 'f08080');
  assert.deepEqual(sheet.getCell('A1').fill, solid('FFF08080'));
  const bytes = await book.xlsx.writeBuffer();
  const files = unzipSync(bytes);
  const xml = strFromU8(files['xl/styles.xml']);
  assert.equal(xml.match(/rgb="FFF08080"/g).length, 1);
  assert.match(xml, /rgb="00F08080"/);
  files['xl/styles.xml'] = strToU8(xml.replace('FFF08080', 'F08080'));
  const loaded = (await new Workbook().xlsx.load(zipSync(files))).getWorksheet();
  assert.deepEqual(loaded.getCell('A1').fill, solid('FFF08080'));
  assert.deepEqual(loaded.getCell('B1').fill, solid('FFF08080'));
  assert.deepEqual(loaded.getCell('C1').fill, solid('00F08080'));
});

test('color validation accepts six or eight digits without relaxing source and tint checks', () => {
  const sheet = new Workbook().addWorksheet('Colors', {
    properties: { tabColor: { argb: '00ff00' } },
  });
  assert.equal(sheet.properties.tabColor.argb, 'FF00FF00');
  const cell = sheet.getCell('A1');
  cell.font = { color: { argb: 'abcdef', tint: 0.1 } };
  cell.border = { top: { style: 'thin', color: { argb: '123456' } } };
  assert.deepEqual(cell.font.color, { argb: 'abcdef', tint: 0.1 });
  assert.deepEqual(cell.model.style.font.color, { argb: 'FFABCDEF', tint: 0.1 });
  assert.equal(cell.border.top.color.argb, 'FF123456');
  const prior = cell.font;
  for (const argb of [
    'fff',
    '12345',
    'abcdefg',
    '1234567',
    '123456789',
    '#f08080',
    'g08080',
    'ffffff ',
    123456,
    null,
  ]) {
    assert.throws(() => {
      cell.font = { color: { argb } };
    }, RangeError);
    assert.equal(cell.font, prior);
  }
  for (const color of [
    { argb: 'abcdef', indexed: 1 },
    { argb: 'abcdef', tint: 1.1 },
  ]) {
    assert.throws(() => {
      cell.font = { color };
    }, RangeError);
    assert.equal(cell.font, prior);
  }
});
