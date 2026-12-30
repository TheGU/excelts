import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const png = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
  'base64',
);
const drawing = (data) =>
  strFromU8(unzipSync(data)['xl/drawings/drawing1.xml'] ?? new Uint8Array());
const load = async (data) => (await new Workbook().xlsx.load(data)).getWorksheet();
function setup(position) {
  const book = new Workbook(),
    sheet = book.addWorksheet('One'),
    id = book.addImage({ extension: 'png', buffer: png });
  if (position) sheet.addImage(id, position);
  return { book, sheet, id };
}
const sized = { tl: { col: 1, row: 1 }, ext: { width: 200, height: 100 } };

async function streamed(build) {
  const out = new PassThrough(),
    chunks = [];
  out.on('data', (chunk) => chunks.push(chunk));
  const book = new stream.xlsx.WorkbookWriter({ stream: out });
  const sheet = book.addWorksheet('One');
  const id = book.addImage({ extension: 'png', buffer: png });
  build(sheet, id);
  await book.commit();
  return Buffer.concat(chunks);
}

test('rotation and alternative text are saved and loaded', async () => {
  const altText = 'Logo <"A&B">\nline\t_x0041_';
  const { book, sheet } = setup({ ...sized, rotation: 30, altText });
  assert.equal(sheet.getImages()[0].range.rotation, 30);
  assert.equal(sheet.getImages()[0].model.range.altText, altText);
  const data = await book.xlsx.writeBuffer();
  const xml = drawing(data);
  assert.match(xml, /descr="Logo &lt;&quot;A&amp;B&quot;&gt;&#10;line&#9;_x005F_x0041_"/);
  assert.match(
    xml,
    /<a:xfrm rot="1800000"><a:off x="609600" y="190500"\/><a:ext cx="1905000" cy="952500"\/><\/a:xfrm>/,
  );
  const again = (await load(data)).getImages()[0];
  assert.equal(again.range.rotation, 30);
  assert.equal(again.range.altText, altText);
});

test('a quarter turn swaps the upright size around the same center', async () => {
  for (const rotation of [45, 90, 134, 225, 270, 314]) {
    const { book } = setup({ ...sized, rotation });
    assert.match(
      drawing(await book.xlsx.writeBuffer()),
      /<a:off x="1085850" y="-285750"\/><a:ext cx="952500" cy="1905000"\/>/,
      String(rotation),
    );
  }
  for (const rotation of [44, 135, 180, 224, 315]) {
    const { book } = setup({ ...sized, rotation });
    assert.match(
      drawing(await book.xlsx.writeBuffer()),
      /<a:off x="609600" y="190500"\/><a:ext cx="1905000" cy="952500"\/>/,
      String(rotation),
    );
  }
});

test('the rotated size of two corners follows column widths and row heights', async () => {
  const { book, sheet, id } = setup();
  sheet.getColumn(1).width = 20;
  sheet.getColumn(2).hidden = true;
  sheet.getRow(1).height = 30;
  sheet.addImage(id, { tl: { col: 2, row: 1 }, br: { col: 4, row: 3 }, rotation: 90 });
  // Column A is 140 pixels, B is hidden, C and D are 64 pixels each.
  assert.match(
    drawing(await book.xlsx.writeBuffer()),
    /<a:off x="1752600" y="-38100"\/><a:ext cx="381000" cy="1219200"\/>/,
  );
});

test('rotation is kept from 0 up to 360 and both can change and be unset', async () => {
  const { sheet } = setup({ ...sized, rotation: -90, altText: 'a' });
  const [picture] = sheet.getImages();
  assert.equal(picture.range.rotation, 270);
  picture.range.rotation = 725;
  assert.equal(picture.range.rotation, 5);
  picture.range.rotation = 0.1;
  assert.equal(picture.range.rotation, 0.1);
  picture.range.altText = 'b';
  assert.equal(picture.range.altText, 'b');
  for (const [field, value, error] of [
    ['rotation', NaN, RangeError],
    ['rotation', '90', TypeError],
    ['altText', 5, TypeError],
    ['altText', '\ud800', TypeError],
  ]) {
    assert.throws(() => (picture.range[field] = value), error);
  }
  assert.equal(picture.range.rotation, 0.1);
  assert.equal(picture.range.altText, 'b');
  picture.range.rotation = undefined;
  picture.range.altText = null;
  assert.equal(picture.range.rotation, undefined);
  assert.equal(picture.range.altText, undefined);
  assert.deepEqual(Object.keys(picture.model.range).sort(), ['editAs', 'ext', 'tl']);
  assert.throws(() => sheet.addImage(0, { ...sized, rotation: Infinity }), RangeError);
  assert.equal(sheet.getImages().length, 1);
});

test('models copy rotation and alternative text', () => {
  const { book } = setup({ ...sized, rotation: 90, altText: 'a' });
  const copy = new Workbook();
  copy.model = book.model;
  const sheet = new Workbook();
  sheet.addImage({ extension: 'png', buffer: png });
  const target = sheet.addWorksheet('Two');
  target.model = book.getWorksheet().model;
  for (const s of [copy.getWorksheet(), target]) {
    assert.equal(s.getImages()[0].range.rotation, 90);
    assert.equal(s.getImages()[0].range.altText, 'a');
  }
});

test('plain pictures write no new XML, and empty values are not written', async () => {
  const plain = drawing(await setup(sized).book.xlsx.writeBuffer());
  const empty = drawing(
    await setup({ ...sized, rotation: 360, altText: '' }).book.xlsx.writeBuffer(),
  );
  assert.equal(empty, plain);
  assert.doesNotMatch(plain, /descr|xfrm/);
});

test('a malformed rotation is ignored on load', async () => {
  const { book } = setup({ ...sized, rotation: 30 });
  const parts = unzipSync(await book.xlsx.writeBuffer());
  for (const rot of ['x', '1e999', '-5400000']) {
    const name = 'xl/drawings/drawing1.xml';
    const data = zipSync({
      ...parts,
      [name]: strToU8(strFromU8(parts[name]).replace('rot="1800000"', `rot="${rot}"`)),
    });
    const [picture] = (await load(data)).getImages();
    assert.equal(picture.range.rotation, rot === '-5400000' ? 270 : undefined, rot);
  }
});

test('the streaming writer places rotated pictures by committed row heights', async () => {
  const build = (sheet, id) => {
    sheet.addImage(id, { ...sized, tl: { col: 0, row: 2 }, rotation: 90, altText: 'a' });
    sheet.getRow(1).height = 30;
    sheet.getRow(1).commit?.();
  };
  const xml = drawing(await streamed(build));
  assert.match(xml, /descr="a"/);
  assert.match(xml, /<a:off x="476250" y="/);
  const { book, sheet, id } = setup();
  build(sheet, id);
  assert.equal(xml, drawing(await book.xlsx.writeBuffer()));
});

test('removeImage removes one placement', async () => {
  const { book, sheet, id } = setup(sized);
  sheet.addImage(id, 'D4:E6');
  sheet.addBackgroundImage(id);
  const [first, second] = sheet.getImages();
  const other = book.addWorksheet('Two');
  assert.equal(other.removeImage(first), false);
  assert.equal(sheet.removeImage(first), true);
  assert.equal(sheet.removeImage(first), false);
  assert.deepEqual(sheet.getImages(), [second]);
  assert.equal(second.imageId, id);
  assert.equal(sheet.getBackgroundImageId(), id);
  for (const bad of [undefined, null, 0, {}, { type: 'image', imageId: 0 }, second.model])
    assert.throws(() => sheet.removeImage(bad), TypeError);
  assert.equal(sheet.removeImage(second), true);
  const data = await book.xlsx.writeBuffer();
  assert.equal(drawing(data), '');
  assert.equal((await load(data)).getImages().length, 0);
  assert.equal(book.getImage(id).extension, 'png');
});

test('removeImage works in the streaming writer until the sheet is committed', async () => {
  let saved;
  const data = await streamed((sheet, id) => {
    sheet.addImage(id, sized);
    assert.equal(sheet.removeImage(sheet.getImages()[0]), true);
    saved = sheet;
  });
  assert.equal(drawing(data), '');
  assert.throws(() => saved.removeImage({}), /committed|placement/);
});
