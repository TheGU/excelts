import assert from 'node:assert/strict';
import { test } from 'node:test';
import { PassThrough } from 'node:stream';
import { strFromU8, unzipSync, zipSync, strToU8 } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const blank = () => {
  const book = new Workbook();
  return { book, sheet: book.addWorksheet('Data') };
};
const parts = async (book) =>
  Object.fromEntries(
    Object.entries(unzipSync(await book.xlsx.writeBuffer())).map(([name, bytes]) => [
      name,
      strFromU8(bytes),
    ]),
  );
const drawing = async (book) => (await parts(book))['xl/drawings/drawing1.xml'];
const load = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());
const shapes = async (book) => (await load(book)).getWorksheet('Data').getShapes();
const corners = ({ tl, br }) => [tl.col, tl.row, br.col, br.row];

test('a text box is written as Excel writes one', async () => {
  const { book, sheet } = blank();
  sheet.addShape({ textBox: true, text: 'This is some text' }, 'E9:G14');
  const xml = await drawing(book);
  assert.match(xml, /<xdr:cNvSpPr txBox="1"\/>/);
  assert.match(
    xml,
    /<a:xfrm><a:off x="2438400" y="1524000"\/><a:ext cx="1828800" cy="1143000"\/><\/a:xfrm><a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom><a:solidFill><a:schemeClr val="lt1"\/><\/a:solidFill><a:ln w="9525" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"><a:shade val="50000"\/><\/a:schemeClr><\/a:solidFill><\/a:ln>/,
  );
  assert.match(xml, /<a:fontRef idx="minor"><a:schemeClr val="dk1"\/>/);
  assert.match(
    xml,
    /<a:bodyPr wrap="square" rtlCol="0" anchor="t"\/><a:lstStyle\/><a:p><a:r><a:rPr lang="en-US" sz="1100"\/><a:t>This is some text<\/a:t>/,
  );
});

test('a shape without a look follows the theme', async () => {
  const { book, sheet } = blank();
  const added = sheet.addShape({}, 'B2:D5');
  assert.deepEqual([added.type, added.loaded, added.options], ['rect', false, {}]);
  assert.deepEqual(sheet.getShapes(), [added]);
  const xml = await drawing(book);
  assert.match(xml, /<a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom><\/xdr:spPr>/);
  assert.match(xml, /<a:fillRef idx="1"><a:schemeClr val="accent1"\/>/);
  assert.match(xml, /<a:fontRef idx="minor"><a:schemeClr val="lt1"\/>/);
  assert.doesNotMatch(xml, /txBody|txBox/);
});

test('every setting reaches the file and is read back', async () => {
  const { book, sheet } = blank();
  const options = {
    type: 'roundRect',
    text: 'Read <me>\n\nnow',
    fill: { argb: 'FFFFF2CC' },
    line: { color: { theme: 5, tint: -0.25 }, width: 1.5, style: 'dash' },
    align: { horizontal: 'center', vertical: 'middle' },
    font: {
      name: 'Arial',
      size: 14,
      bold: true,
      italic: true,
      underline: 'double',
      strike: true,
      vertAlign: 'superscript',
      color: { argb: 'FF112233' },
    },
    altText: 'A "hint"',
    rotation: 90,
  };
  sheet.addShape(options, 'B2:D5');
  const [shape] = await shapes(book);
  assert.equal(shape.loaded, true);
  assert.equal(shape.type, 'roundRect');
  assert.deepEqual(shape.options, options);
  assert.deepEqual(corners(shape.range), [1, 1, 4, 5]);
  const xml = await drawing(book);
  assert.match(xml, /<a:xfrm rot="5400000">/);
  assert.match(
    xml,
    /<a:ln w="19050"><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"\/>/,
  );
});

test('rich text, no fill and no line', async () => {
  const { book, sheet } = blank();
  const richText = [
    { text: 'Big', font: { size: 20, bold: true } },
    { text: ' and\nsmall', font: { size: 8 } },
  ];
  sheet.addShape({ text: { richText }, fill: null, line: null, rotation: -90 }, 'B2:D5');
  const [{ options }] = await shapes(book);
  assert.deepEqual(options.text.richText, [
    { text: 'Big', font: { size: 20, bold: true } },
    { text: ' and\n', font: { size: 8 } },
    { text: 'small', font: { size: 8 } },
  ]);
  assert.deepEqual([options.fill, options.line, options.rotation], [null, null, 270]);
  assert.match(await drawing(book), /<a:noFill\/><a:ln><a:noFill\/><\/a:ln>/);
});

test('an unknown type is refused without the list of all names', () => {
  const sheet = new Workbook().addWorksheet('Data');
  for (const type of ['star', 5])
    assert.throws(() => sheet.addShape({ type }, 'A1:B2'), {
      message: 'Invalid shape setting type: expected a preset shape, such as rect or ellipse',
    });
});

test('wrong options throw before anything changes', () => {
  const { sheet } = blank();
  const cases = [
    [{ type: 'rectangle' }, RangeError],
    [{ colour: 'red' }, TypeError],
    [{ text: 5 }, TypeError],
    [{ text: {} }, TypeError],
    [{ text: 'x'.repeat(32768) }, RangeError],
    [{ text: { richText: [{ text: '\ud800' }] } }, TypeError],
    [{ fill: {} }, RangeError],
    [{ fill: 'red' }, TypeError],
    [{ line: { width: -1 } }, RangeError],
    [{ line: { style: 'wavy' } }, RangeError],
    [{ align: { horizontal: 'middle' } }, RangeError],
    [{ font: { size: 'big' } }, RangeError],
    [{ rotation: NaN }, RangeError],
    [{ textBox: 1 }, TypeError],
  ];
  for (const [options, error] of cases)
    assert.throws(() => sheet.addShape(options, 'A1:B2'), error, JSON.stringify(options));
  assert.throws(() => sheet.addShape({}), TypeError);
  assert.throws(() => sheet.addShape({}, { tl: { col: 0, row: 0 }, hyperlinks: {} }), TypeError);
  assert.throws(() => sheet.removeShape({ type: 'rect' }), TypeError);
  assert.equal(sheet.getShapes().length, 0);
});

test('pictures, charts and shapes keep the order in which they were added', async () => {
  const { book, sheet } = blank();
  sheet.addRows([[1], [2]]);
  const imageId = book.addImage({ buffer: new Uint8Array([1]), extension: 'png' });
  const chart = { type: 'column', series: [{ values: 'A1:A2' }] };
  sheet.addShape({ altText: 'one' }, 'A1:B2');
  sheet.addChart(chart, 'C1:F8');
  sheet.addImage(imageId, 'A3:B4');
  sheet.addShape({ altText: 'two' }, 'A5:B6');
  sheet.addChart(chart, 'C9:F12');
  sheet.addShape({ altText: 'three' }, 'A7:B8');
  const order = (xml) =>
    [...xml.matchAll(/<xdr:cNvPr id="\d+" name="(\w+)[^>]*?(?: descr="(\w+)")?[/>]/g)].map(
      (m) => m[2] ?? m[1],
    );
  const expected = ['one', 'Chart', 'Picture', 'two', 'Chart', 'three'];
  assert.deepEqual(order(await drawing(book)), expected);
  const ids = [...(await drawing(book)).matchAll(/<xdr:cNvPr id="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, 6);
  const clone = new Workbook();
  clone.model = book.model;
  assert.deepEqual(order(await drawing(clone)), expected);
  const other = blank();
  other.book.addImage({ buffer: new Uint8Array([1]), extension: 'png' });
  const target = other.sheet;
  target.model = sheet.model;
  assert.deepEqual(order(await drawing(other.book)), expected);
  assert.equal(target.getShapes().length, 3);
  assert.equal(target.getCharts().length, 2);
});

test('loaded shapes can be listed, moved, removed and copied', async () => {
  const { book, sheet } = blank();
  sheet.addShape({ text: 'keep' }, 'B2:D5');
  sheet.addShape({ type: 'ellipse' }, { tl: { col: 5, row: 1 }, ext: { width: 50, height: 40 } });
  const copy = await load(book),
    data = copy.getWorksheet('Data');
  const [first, second] = data.getShapes();
  assert.deepEqual(data.getShapes(), [first, second]);
  assert.deepEqual(data.getCharts(), []);
  assert.equal(second.type, 'ellipse');
  first.range.tl.row = 2;
  assert.equal(data.removeShape(second), true);
  assert.equal(data.removeShape(second), false);
  const added = data.addShape({ text: 'new' }, 'F2:G4');
  assert.deepEqual(data.getShapes(), [first, added]);
  const clone = new Workbook();
  clone.model = copy.model;
  for (const made of [copy, clone]) {
    const [kept, fresh] = await shapes(made);
    assert.deepEqual(
      [kept.options.text, kept.range.tl.row, fresh.options.text],
      ['keep', 2, 'new'],
    );
  }
  assert.equal(data.removeShape(first), true);
  assert.equal(data.removeShape(added), true);
  assert.equal((await parts(copy))['xl/drawings/drawing1.xml'], undefined);
});

test('a shape that cannot be read is kept but not listed', async () => {
  const { book, sheet } = blank();
  sheet.addShape({ text: 'x' }, 'B2:D5');
  const change = async (from, to) => {
    const files = unzipSync(await book.xlsx.writeBuffer());
    const name = 'xl/drawings/drawing1.xml';
    files[name] = strToU8(strFromU8(files[name]).replace(from, to));
    return new Workbook().xlsx.load(zipSync(files));
  };
  const long = await change('<a:t>x</a:t>', `<a:t>${'x'.repeat(40000)}</a:t>`);
  assert.deepEqual(long.getWorksheet('Data').getShapes(), []);
  assert.match(await drawing(long), /x{40000}/);
  const custom = await change(
    /<a:prstGeom.*?<\/a:prstGeom>/,
    '<a:custGeom><a:pathLst/></a:custGeom>',
  );
  assert.equal(custom.getWorksheet('Data').getShapes()[0].type, 'other');
});

test('a streaming worksheet takes shapes until it is committed', async () => {
  const out = new PassThrough();
  const chunks = [];
  out.on('data', (chunk) => chunks.push(chunk));
  const book = new stream.xlsx.WorkbookWriter({ stream: out });
  const sheet = book.addWorksheet('Data');
  const added = sheet.addShape({ text: 'streamed' }, 'B2:D5');
  sheet.addRow([1]).commit();
  sheet.commit();
  assert.throws(() => sheet.addShape({}, 'A1:B2'), /committed/);
  assert.throws(() => sheet.removeShape(added), /committed/);
  await book.commit();
  const copy = await new Workbook().xlsx.load(Buffer.concat(chunks));
  assert.equal(copy.getWorksheet('Data').getShapes()[0].options.text, 'streamed');
});
