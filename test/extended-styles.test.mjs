import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { Workbook, stream } from '@thegu/excelts';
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
    shadow: true,
    condense: true,
    extend: true,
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
test('every font flag passes the streaming writer and reader, and an off flag is not written', async () => {
  const font = { shadow: true, condense: true, extend: true, outline: true };
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true, useSharedStrings: true });
  const sheet = writer.addWorksheet();
  const cell = sheet.getCell('A1');
  cell.value = { richText: [{ text: 'Title', font }] };
  cell.font = font;
  // A font can take its settings from a prototype.
  const inherited = { name: 'Inherited' };
  sheet.getCell('C1').font = Object.assign(Object.create(font), inherited);
  sheet.getCell('B1').font = { name: 'Arial', shadow: 0, condense: false, extend: null };
  for (const flag of ['shadow', 'condense', 'extend'])
    assert.throws(() => (cell.font = { [flag]: 'maybe' }), /style flag/);
  await writer.commit();
  const bytes = writer.stream.toBuffer();
  const styles = strFromU8(unzipSync(bytes)['xl/styles.xml']);
  assert.match(styles, /<font><condense\/><extend\/><outline\/><shadow\/><\/font>/);
  assert.match(styles, /<font><name val="Arial"\/><\/font>/);
  assert.match(
    styles,
    /<name val="Inherited"\/><condense\/><extend\/><outline\/><shadow\/><\/font>/,
  );
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), {
    styles: 'cache',
    sharedStrings: 'cache',
    worksheets: 'emit',
  });
  for await (const tab of reader)
    for await (const row of tab) {
      assert.deepEqual(row.getCell(1).font, font);
      assert.deepEqual(row.getCell(1).value.richText[0].font, font);
    }
});
test('a border color applies to every line without its own, in both writers', async () => {
  const color = { argb: 'FFFF0000' },
    blue = { argb: 'FF0000FF' },
    line = { style: 'thin' };
  const border = { color, left: line, right: { ...line, color: blue }, top: {}, diagonal: line };
  const expected = {
    left: { ...line, color },
    right: { ...line, color: blue },
    diagonal: { ...line, color },
  };
  const fill = (sheet) => {
    sheet.getCell('A1').border = border;
    // The same line object without a default color stays automatic.
    sheet.getCell('B1').border = { left: line };
    sheet.getRow(2).border = { left: line, color: blue };
    sheet.getCell('A2').value = 1;
    assert.equal(sheet.getCell('A1').border, border);
    assert.throws(() => (sheet.getCell('C1').border = { top: line, color: { argb: 'red' } }));
    sheet.getCell('D1').border = { color };
  };
  const book = new Workbook();
  fill(book.addWorksheet());
  const model = new Workbook();
  model.model = book.model;
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  fill(writer.addWorksheet());
  await writer.commit();
  for (const bytes of [
    await book.xlsx.writeBuffer(),
    await model.xlsx.writeBuffer(),
    writer.stream.toBuffer(),
  ]) {
    const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.deepEqual(sheet.getCell('A1').border, expected);
    assert.deepEqual(sheet.getCell('B1').border, { left: line });
    assert.deepEqual(sheet.getCell('A2').border, { left: { ...line, color: blue } });
  }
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
    { font: { vertAlign: 'middle' } },
    { alignment: { indent: 251 } },
    { alignment: { textRotation: Infinity } },
    { protection: { hidden: 2 } },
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
    assert.equal(cell.border.right?.style, borders[i]);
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
    for (const bad of [-0.1, 1.1, Infinity, NaN, null, 'x']) {
      assert.throws(() => {
        cell.fill = { ...extended.fill, center: { ...extended.fill.center, [key]: bad } };
      }, RangeError);
      assert.equal(cell.fill, before);
    }
  }
});

test('invalid imported gradient edges drop the fill and keep the other formatting', async () => {
  const source = new Workbook();
  source.addWorksheet().getCell('A1').style = { fill: extended.fill, font: { italic: true } };
  const files = unzipSync(await source.xlsx.writeBuffer());
  const xml = strFromU8(files['xl/styles.xml']);
  for (const bad of ['right="-0.2"', 'bottom="1.2"', 'right="NaN"']) {
    const key = bad.split('=')[0];
    const updated = xml.replace(new RegExp(key + '="[^"]*"'), bad);
    assert.notEqual(updated, xml);
    files['xl/styles.xml'] = strToU8(updated);
    const cell = (await new Workbook().xlsx.load(zipSync(files))).getWorksheet().getCell('A1');
    assert.equal(cell.fill, undefined, bad);
    assert.equal(cell.font.italic, true);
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

test('empty partial colors stay linked in models and use automatic color in XLSX', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Colors');
  const color = {};
  const a = sheet.getCell('A1');
  a.value = 1;
  a.font = { bold: true, color };
  a.fill = { type: 'pattern', pattern: 'solid', fgColor: color };
  a.border = { left: { style: 'thin', color } };
  const b = sheet.getCell('B1');
  b.value = 2;
  b.font = { italic: true, color };
  const copy = new Workbook();
  copy.model = book.model;
  const copied = copy.getWorksheet().getCell('A1');
  assert.deepEqual(copied.font.color, {});
  assert.equal(copied.font.color, copied.fill.fgColor);
  assert.equal(copied.font.color, copied.border.left.color);
  assert.equal(copied.font.color, copy.getWorksheet().getCell('B1').font.color);
  copied.font.color.theme = 2;
  assert.equal(copied.fill.fgColor.theme, 2);
  assert.deepEqual(color, {});
  const bytes = await book.xlsx.writeBuffer();
  const styles = strFromU8(unzipSync(bytes)['xl/styles.xml']);
  assert.match(styles, /<fgColor auto="1"\/>/);
  assert.doesNotMatch(styles, /NaN|undefined/);
  const restored = (await new Workbook().xlsx.load(bytes)).getWorksheet().getCell('A1');
  for (const field of [restored.font.color, restored.fill.fgColor, restored.border.left.color])
    assert.deepEqual(field, { auto: true });
  color.argb = 'abcdef';
  assert.equal(b.font.color.argb, 'abcdef');
  const edited = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.deepEqual(edited.getCell('B1').font.color, { argb: 'FFABCDEF' });
});

test('tab colors, rich text and notes apply the same partial color rules', async () => {
  const book = new Workbook();
  for (const color of [{}, { argb: 'FF112233', theme: 3 }]) {
    const sheet = book.addWorksheet();
    sheet.properties.tabColor = color;
    const cell = sheet.getCell('A1');
    cell.value = { richText: [{ font: { bold: true, color }, text: 'Test' }] };
    cell.note = { texts: [{ font: { bold: true, color }, text: 'Note' }] };
  }
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const [i, expected] of [{ auto: true }, { argb: 'FF112233' }].entries()) {
    const sheet = loaded.worksheets[i];
    const cell = sheet.getCell('A1');
    assert.deepEqual(sheet.properties.tabColor, expected);
    assert.deepEqual(cell.value.richText[0].font.color, expected);
    assert.deepEqual(cell.note.texts[0].font.color, expected);
  }
});

test('ARGB overrides a theme on export without deleting the editable theme', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const color = { argb: 'FF112233', theme: 3 };
  const cell = sheet.getCell('A1');
  cell.value = 1;
  cell.font = { color };
  assert.deepEqual(cell.model.style.font.color, color);
  const read = async () =>
    (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet().getCell('A1')
      .font.color;
  assert.deepEqual(await read(), { argb: 'FF112233' });
  assert.deepEqual(cell.font.color, { argb: 'FF112233', theme: 3 });
  delete color.argb;
  assert.deepEqual(await read(), { theme: 3 });
  color.argb = 'FF112233';
  color.theme = 12;
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  color.theme = 3;
  assert.deepEqual(await read(), { argb: 'FF112233' });
});

test('partial color inputs keep invalid assignments atomic and prefer RGB on import', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const cell = sheet.getCell('A1');
  cell.value = 1;
  cell.font = { color: { argb: 'FF112233' } };
  const original = cell.font;
  for (const color of [
    { argb: 'bad', theme: 0 },
    { argb: 'FF112233', theme: 14 },
    { argb: 'FF112233', auto: true },
    { theme: 2, indexed: 1 },
    { theme: 1, auto: false },
    { rgb: 'FF112233' },
    [],
    new Date(0),
    1,
  ]) {
    assert.throws(() => {
      cell.font = { color };
    });
    assert.equal(cell.font, original);
  }
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/styles.xml';
  const xml = strFromU8(parts[path]);
  assert.match(xml, /rgb="FF112233"/);
  for (const extra of ['theme="3"', 'auto="1"', 'indexed="1"']) {
    parts[path] = strToU8(xml.replace('rgb="FF112233"', 'rgb="FF112233" ' + extra));
    const copy = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet();
    assert.deepEqual(copy.getCell('A1').font.color, { argb: 'FF112233' }, extra);
  }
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
    [cell.alignment, 'indent', 251],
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

test('alignment values that ExcelJS drops stay on the cell and out of the file', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.getCell('A1').alignment = { indent: -1 };
  sheet.getCell('B1').alignment = { textRotation: -91 };
  sheet.getCell('C1').alignment = { textRotation: 91 };
  assert.equal(sheet.getCell('C1').alignment.textRotation, 91);
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  for (const address of ['A1', 'B1', 'C1'])
    assert.equal(copy.getCell(address).alignment, undefined);
});
