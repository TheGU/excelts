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
  assert.equal(c.border.diagonal.color, extended.border.diagonal.color);
  assert.equal(c.fill.stops[0].color, extended.fill.stops[0].color);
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
  for (const field of ['fill', 'alignment', 'border']) assert.deepEqual(cell[field], c[field]);
  assert.deepEqual(copy.getCell('B2').fill, s.getCell('B2').fill);
  assert.deepEqual(copy.getRow(3).border, c.border);
  assert.deepEqual(cell.protection, { locked: false, hidden: false });
  assert.deepEqual(copy.getColumn(3).protection, cell.protection);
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

test('path gradients preserve edits to asymmetric centers through model transfers', async () => {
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
    assert.deepEqual(s.getCell('A1').fill.center, mutable);
    assert.deepEqual(s.getCell('B1').fill.center, second);
    assert.equal(s.getCell('B1').model.style.fill.center.bottom, 0);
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
  assert.equal(sheet.getCell('A1').fill, coral);
  assert.deepEqual(sheet.getCell('A1').model.style.fill, solid('FFF08080'));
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
  assert.equal(sheet.properties.tabColor.argb, '00ff00');
  assert.equal(sheet.model.properties.tabColor.argb, 'FF00FF00');
  const cell = sheet.getCell('A1');
  cell.font = { color: { argb: 'abcdef', tint: 0.1 } };
  cell.border = { top: { style: 'thin', color: { argb: '123456' } } };
  assert.deepEqual(cell.font.color, { argb: 'abcdef', tint: 0.1 });
  assert.deepEqual(cell.model.style.font.color, { argb: 'FFABCDEF', tint: 0.1 });
  assert.equal(cell.border.top.color.argb, '123456');
  assert.equal(cell.model.style.border.top.color.argb, 'FF123456');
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

test('style fields keep their caller objects through edits and detach on replacement', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const a = sheet.getCell('A1');
  const b = sheet.getCell('B1');
  a.value = 1;
  b.value = 2;
  const fields = structuredClone(extended);
  for (const key of ['alignment', 'protection', 'fill', 'border']) {
    a[key] = fields[key];
    b.style[key] = fields[key];
    assert.equal(a.style[key], fields[key]);
    assert.equal(b[key], fields[key]);
  }
  const before = a.model;
  a.alignment.indent = 7;
  b.protection.hidden = false;
  fields.fill.stops[0].color = { argb: 'FF998877' };
  fields.border.left.color.indexed = 5;
  assert.deepEqual(before.style.alignment, extended.alignment);
  assert.deepEqual(before.style.fill, extended.fill);
  assert.deepEqual(before.style.border, extended.border);
  assert.deepEqual(before.style.protection, extended.protection);
  a.alignment = { horizontal: 'right' };
  fields.alignment.indent = 8;
  assert.equal(a.alignment.indent, undefined);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet().getCell('B1');
  assert.equal(loaded.alignment.indent, 8);
  assert.equal(loaded.protection.hidden, false);
  assert.equal(loaded.fill.stops[0].color.argb, 'FF998877');
  assert.equal(loaded.border.left.color.indexed, 5);
  loaded.fill.stops[0].color.argb = 'FF123456';
  const again = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(again.getWorksheet().getCell('B1').fill.stops[0].color.argb, 'FF123456');
});

test('late style edits are validated on export and can be corrected', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  cell.style = extended;
  for (const [field, property, bad] of [
    [cell.alignment, 'indent', -1],
    [cell.protection, 'locked', 123],
    [cell.fill.stops[0], 'position', 2],
    [cell.border.left, 'style', 'broken'],
  ]) {
    const valid = field[property];
    field[property] = bad;
    assert.throws(() => cell.model);
    await assert.rejects(book.xlsx.writeBuffer());
    field[property] = valid;
  }
  await book.xlsx.writeBuffer();
});

test('new cells share each applicable axis field and row defaults take priority', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.getRow(2),
    column = sheet.getColumn(3);
  const alignment = { horizontal: 'center' },
    protection = { locked: false },
    border = { left: { style: 'thin' } };
  row.style.alignment = alignment;
  column.alignment = { horizontal: 'left' };
  column.style.border = border;
  row.protection = protection;
  const cell = sheet.getCell('C2');
  assert.equal(cell.alignment, alignment);
  assert.equal(cell.border, border);
  assert.equal(cell.protection, protection);
  border.left.style = 'double';
  assert.equal(cell.border.left.style, 'double');
  const override = { vertical: 'top' };
  row.alignment = override;
  assert.equal(cell.alignment, override);
  assert.equal(cell.border, border);
});

test('ordinary cell protection fills omitted flags at import without inventing protection on plain cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.addRow([1, 2, 3]);
  sheet.getCell('A1').protection = { locked: false };
  sheet.getCell('B1').protection = { hidden: true };
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.deepEqual(copy.getCell('A1').protection, { locked: false, hidden: false });
  assert.deepEqual(copy.getCell('B1').protection, { locked: true, hidden: true });
  assert.equal(copy.getCell('C1').protection, undefined);
});

test('a style snapshot validates the exact values it captures from getters', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  const reads = { horizontal: 0, locked: 0, style: 0, pattern: 0 };
  cell.style = {
    alignment: {
      get horizontal() {
        return ++reads.horizontal === 1 ? 'left' : 'invalid';
      },
    },
    protection: {
      get locked() {
        return ++reads.locked === 1 ? false : 123;
      },
    },
    border: {
      top: {
        get style() {
          return ++reads.style === 1 ? 'thin' : 'invalid';
        },
      },
    },
    fill: {
      type: 'pattern',
      get pattern() {
        return ++reads.pattern === 1 ? 'solid' : 'invalid';
      },
    },
  };
  assert.deepEqual(reads, { horizontal: 1, locked: 1, style: 1, pattern: 1 });
  // Each later capture must validate again because the input remains live.
  assert.throws(() => cell.model, RangeError);
  for (const key of Object.keys(reads)) reads[key] = 0;
  const { style } = cell.model;
  assert.deepEqual(reads, { horizontal: 1, locked: 1, style: 1, pattern: 1 });
  assert.equal(style.alignment.horizontal, 'left');
  assert.equal(style.protection.locked, false);
  assert.equal(style.border.top.style, 'thin');
  assert.equal(style.fill.pattern, 'solid');
});
