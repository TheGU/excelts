import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
import { mkdtemp, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
const tiny =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
const png = () => Uint8Array.from(Buffer.from(tiny, 'base64'));

test('shared PNG media round trips as backgrounds, cell ranges and fixed sizes with links', async () => {
  const book = new Workbook(),
    s = book.addWorksheet(),
    b = book.addWorksheet();
  const bytes = png(),
    id = book.addImage({ extension: 'png', buffer: bytes });
  assert.equal(id, 0);
  assert.equal(book.getImage(id).type, 'image');
  assert.equal(book.getImage(id).buffer, bytes);
  bytes[0] = 0;
  assert.equal(book.getImage(id).buffer[0], 0);
  bytes.set(png());
  s.getColumn(2).width = 20;
  s.getRow(3).height = 32;
  s.addImage(id, 'A1:C4');
  s.addImage(id, {
    tl: { col: 1.5, row: 2.25 },
    ext: { width: 120, height: 80 },
    hyperlinks: { hyperlink: 'https://example.org/?x=1&y=2', tooltip: 'Open & view' },
  });
  s.addBackgroundImage(id);
  b.addBackgroundImage(id);
  s.getCell('A1').value = { text: 'Home', hyperlink: 'https://example.org' };
  s.getCell('B1').note = 'Sample';
  s.addTable({ name: 'Data', ref: 'G2', columns: [{ name: 'Title' }], rows: [['A']] });
  const data = await book.xlsx.writeBuffer();
  const parts = unzipSync(data);
  assert.deepEqual(parts['xl/media/image1.png'], png());
  assert.equal(Object.keys(parts).filter((p) => p.startsWith('xl/media/')).length, 1);
  const copy = await new Workbook().xlsx.load(data);
  assert.deepEqual(copy.getImage(0).buffer, png());
  const sheet = copy.getWorksheet();
  assert.equal(sheet.getBackgroundImageId(), 0);
  assert.equal(copy.getWorksheet(2).getBackgroundImageId(), 0);
  const [range, fixed] = sheet.getImages();
  assert.equal(range.range.br.row, 4);
  assert.equal(range.range.br.col, 3);
  assert.equal(range.range.editAs, 'oneCell');
  assert.equal(fixed.range.tl.nativeColOff, 666750);
  assert.equal(fixed.range.tl.nativeRowOff, 101600);
  assert.equal(fixed.range.tl.row, 2.25);
  assert.deepEqual(fixed.range.ext, { width: 120, height: 80 });
  assert.equal(fixed.range.hyperlinks.tooltip, 'Open & view');
  assert.equal(fixed.range.hyperlinks.hyperlink, 'https://example.org/?x=1&y=2');
  assert.equal(sheet.getCell('B1').note, 'Sample');
  assert.equal(sheet.getCell('A1').hyperlink, 'https://example.org');
  assert.equal(sheet.getTable('Data').ref, 'G2');
});
test('local picture corners select the same cells in either order without allocating the grid', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Pictures');
  const imageId = book.addImage({ extension: 'png', buffer: png() });
  for (const ref of ['B3:D6', 'D6:B3', 'B6:D3', '$D3:B$6', 'd6:b3']) sheet.addImage(imageId, ref);
  const [first, ...others] = sheet.getImages();
  for (const picture of others) assert.deepEqual(picture.model, first.model);
  first.model = { type: 'image', imageId, range: '$XFD$1048576:$XFC$1048575' };
  sheet.addImage(imageId, 'C3');
  function check(tab) {
    const images = tab.getImages();
    const corners = ({ range: { tl, br } }) => [tl.col, tl.row, br.col, br.row];
    assert.deepEqual(corners(images[0]), [16382, 1048574, 16384, 1048576]);
    for (const item of images.slice(1, 5)) assert.deepEqual(corners(item), [1, 2, 4, 6]);
    assert.deepEqual(corners(images[5]), [2, 2, 3, 3]);
    assert.equal(tab.rowCount, 0);
    assert.equal(tab.columnCount, 0);
  }
  check(sheet);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  check(copy.getWorksheet());
});

test('invalid picture corners leave the previous placement and drawing count unchanged', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Pictures');
  const imageId = book.addImage({ extension: 'png', buffer: png() });
  sheet.addImage(imageId, 'A1:B2');
  const [picture] = sheet.getImages();
  const held = picture.range;
  for (const range of ['C2:', 'B2:C3:D4', 'Pictures!B2:A1', 'XFE3:A1', 'C1048577:A1', 'A1:B0']) {
    assert.throws(() => sheet.addImage(imageId, range), RangeError);
    assert.throws(() => {
      picture.model = { type: 'image', imageId, range };
    }, RangeError);
    assert.equal(picture.range, held);
    assert.equal(sheet.getImages().length, 1);
  }
});

test('base64, explicit files and raw buffers keep stable numeric indices', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'excelts-img-'));
  try {
    const filename = join(dir, 'synthetic.png');
    await writeFile(filename, png());
    const b = new Workbook(),
      s = b.addWorksheet();
    for (const [i, source] of [
      { base64: 'data:image/png;base64,' + tiny },
      { filename },
      { base64: tiny },
    ].entries()) {
      const id = b.addImage({ extension: 'png', ...source });
      assert.equal(id, i);
      s.addImage(id, { tl: { col: i, row: 1 }, br: { col: i + 1, row: 2.5 }, editAs: 'absolute' });
    }
    const copy = await new Workbook().xlsx.load(await b.xlsx.writeBuffer());
    assert.deepEqual(
      copy
        .getWorksheet()
        .getImages()
        .map((x) => x.imageId),
      [0, 1, 2],
    );
    assert.equal(copy.getWorksheet().getImages()[2].range.editAs, 'absolute');
    assert.deepEqual(copy.getImage(1).buffer, png());
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});
test('invalid sources and media budgets preserve state while missing media is skipped', async () => {
  const b = new Workbook(),
    s = b.addWorksheet();
  for (const value of [
    { extension: '../png', buffer: png() },
    { extension: 'xml', buffer: png() },
    { extension: 'png', base64: '***' },
    { extension: 'png', filename: 'x', buffer: png() },
  ])
    assert.throws(() => b.addImage(value));
  const id = b.addImage({ extension: 'png', buffer: png() });
  assert.throws(() => s.addImage(900, 'A1:B2'));
  assert.throws(() =>
    s.addImage(id, {
      tl: { row: 0, col: 0 },
      ext: { width: 1, height: 1 },
      hyperlinks: { hyperlink: 'bad\u0000' },
    }),
  );
  assert.throws(() => s.addImage(id, { tl: { row: 0, col: 0 }, ext: { width: -1, height: 1 } }));
  assert.throws(() =>
    s.addImage(id, { tl: { row: 0, col: 0 }, ext: { width: -0.00001, height: 1 } }),
  );
  s.addImage(id, 'A1:B2');
  s.addImage(id, 'C2:E3');
  const bytes = await b.xlsx.writeBuffer();
  await assert.rejects(b.xlsx.load(bytes, { limits: { maxImageBytes: 1 } }), { code: 'LIMIT' });
  await assert.rejects(b.xlsx.load(bytes, { limits: { maxImageAnchors: 1 } }), { code: 'LIMIT' });
  const parts = unzipSync(bytes);
  const path = 'xl/drawings/_rels/drawing1.xml.rels';
  parts[path] = strToU8(
    strFromU8(parts[path]).replace('../media/image1.png', '../media/missing.png'),
  );
  assert.equal(b.getWorksheet(), s);
  assert.deepEqual(b.getImage(0).buffer, png());
  const partial = await new Workbook().xlsx.load(zipSync(parts));
  assert.deepEqual(partial.getWorksheet().getImages(), []);
  assert.deepEqual(partial.getImage(0).buffer, png());
});
test('GIF and JPEG package parts retain declared types and opaque payloads', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const samples = [
    ['gif', Uint8Array.from([71, 73, 70, 56, 57, 97])],
    ['jpeg', Uint8Array.from([255, 216, 255, 217])],
  ];
  for (const [extension, buffer] of samples) {
    const id = w.addImage({ extension, buffer });
    s.addImage(id, 'A1:B2');
  }
  const bytes = await w.xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes);
  for (const [i, [extension, buffer]] of samples.entries()) {
    assert.equal(copy.getImage(i).extension, extension);
    assert.deepEqual(copy.getImage(i).buffer, buffer);
  }
});

test('ordered backgrounds survive model transfer and only the latest one is exported', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const first = book.addImage({ extension: 'png', buffer: png() });
  const last = book.addImage({
    extension: 'gif',
    base64: 'R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==',
  });
  assert.equal(sheet.getBackgroundImageId(), undefined);
  sheet.addBackgroundImage(first);
  sheet.addImage(first, 'B2:C3');
  sheet.addBackgroundImage(last);
  assert.equal(sheet.getBackgroundImageId(), first);
  assert.equal(sheet.getImages().length, 1);
  const model = sheet.model;
  assert.deepEqual(
    model.media.map((m) => [m.type, m.imageId]),
    [
      ['background', first],
      ['image', first],
      ['background', last],
    ],
  );
  sheet.model = model;
  const copy = new Workbook();
  copy.model = book.model;
  assert.deepEqual(copy.getWorksheet().model.media, model.media);
  model.media[2].imageId = 77;
  assert.throws(() => {
    sheet.model = model;
  }, /Unknown workbook image/);
  assert.equal(sheet.model.media[2].imageId, last);
  assert.equal(sheet.getBackgroundImageId(), first);
  const bytes = await copy.xlsx.writeBuffer();
  const parts = unzipSync(bytes);
  const xml = strFromU8(parts['xl/worksheets/sheet1.xml']);
  assert.equal(xml.match(/<picture /g).length, 1);
  assert.match(strFromU8(parts['xl/worksheets/_rels/sheet1.xml.rels']), /image2\.gif/);
  const loaded = await new Workbook().xlsx.load(bytes);
  assert.equal(loaded.getImage(loaded.getWorksheet().getBackgroundImageId()).extension, 'gif');
  assert.equal(loaded.getWorksheet().getImages().length, 1);
  assert.equal(copy.getWorksheet().getBackgroundImageId(), first);
  sheet.model = { ...sheet.model, media: [] };
  assert.equal(sheet.getBackgroundImageId(), undefined);
  assert.deepEqual(sheet.getImages(), []);
});

test('getter-backed image links retain the validated target and tooltip through XLSX', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const id = book.addImage({ extension: 'png', buffer: png() });
  class Link {
    get hyperlink() {
      return 'https://example.org/?a=1&b=2';
    }
    get tooltip() {
      return 'See <details>';
    }
  }
  sheet.addImage(id, {
    tl: { col: 0, row: 0 },
    ext: { width: 500, height: 200 },
    hyperlinks: new Link(),
  });
  const expected = { hyperlink: 'https://example.org/?a=1&b=2', tooltip: 'See <details>' };
  const live = sheet.getImages()[0].range.hyperlinks;
  assert.ok(live instanceof Link);
  assert.deepEqual(sheet.model.media[0].hyperlinks, expected);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().getImages()[0].range.hyperlinks, expected);
});

test('image links read supported fields once per capture and ignore unrelated properties', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const id = book.addImage({ extension: 'png', buffer: png() });
  let links = 0,
    tips = 0;
  const hyperlinks = {
    get hyperlink() {
      return 'https://example.org/' + ++links;
    },
    get tooltip() {
      return 'Tip ' + ++tips;
    },
    get metadata() {
      throw new Error('Unrelated property');
    },
  };
  const rect = { tl: { col: 0, row: 0 }, br: { col: 1, row: 1 } };
  sheet.addImage(id, { ...rect, hyperlinks });
  const stored = sheet.getImages()[0].range.hyperlinks;
  assert.equal(stored, hyperlinks);
  assert.deepEqual([links, tips], [1, 1]);
  assert.deepEqual(sheet.model.media[0].hyperlinks, {
    hyperlink: 'https://example.org/2',
    tooltip: 'Tip 2',
  });
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(loaded.getWorksheet().getImages()[0].range.hyperlinks, {
    hyperlink: 'https://example.org/3',
    tooltip: 'Tip 3',
  });
  assert.deepEqual([links, tips], [3, 3]);
  assert.throws(
    () =>
      sheet.addImage(id, {
        ...rect,
        hyperlinks: { hyperlink: 'https://example.org/', tooltip: 3 },
      }),
    TypeError,
  );
  assert.equal(sheet.getImages().length, 1);
});

test('media lookup retains a live registration and exposes document export names', async () => {
  const book = new Workbook();
  book.addWorksheet();
  const source = { extension: 'png', buffer: png() };
  const id = book.addImage(source);
  assert.deepEqual(book.media, [{ ...source, type: 'image' }]);
  assert.equal(book.getImage(-1), undefined);
  assert.equal(book.getImage('map'), undefined);
  const entry = book.getImage(id);
  assert.equal(book.media, book.media);
  assert.equal(book.media[id], entry);
  assert.notEqual(entry, source);
  assert.equal(entry.buffer, source.buffer);
  source.extension = 'gif';
  assert.equal(entry.extension, 'png');
  const snapshot = book.model;
  book.media[id].buffer.fill(0);
  assert.deepEqual(snapshot.media[id].buffer, png());
  assert.equal(entry.buffer[0], 0);
  entry.buffer = png();
  await book.xlsx.writeBuffer();
  assert.equal(book.getImage(id), entry);
  assert.equal(entry.name, 'image1');
  assert.equal(book.getImage(id).index, undefined);
  assert.deepEqual(book.model.media, book.media);
  assert.equal(source.name, undefined);
});

test('model transfers retain shared media bytes but keep registration records and separate bytes independent', async () => {
  const gif = Uint8Array.from(
    Buffer.from('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==', 'base64'),
  );
  const bytes = (value) => (value instanceof ArrayBuffer ? new Uint8Array(value) : value);
  for (const source of [gif, Buffer.from(gif), gif.slice().buffer]) {
    const book = new Workbook();
    const first = book.addWorksheet('One'),
      second = book.addWorksheet('Two');
    const other = source instanceof ArrayBuffer ? source.slice(0) : new Uint8Array(source);
    const [left, right, independent] = [source, source, other].map((buffer) =>
      book.addImage({ extension: 'gif', buffer }),
    );
    first.addImage(left, 'A1:B2');
    second.addImage(right, 'A1:B2');
    second.addImage(independent, 'D1:E2');
    const model = book.model;
    const [a, b, c] = model.media;
    assert.notEqual(a, b);
    assert.equal(a.buffer, b.buffer);
    assert.notEqual(a.buffer, source);
    assert.notEqual(a.buffer, c.buffer);
    assert.notEqual(a.buffer, book.model.media[0].buffer);
    assert.equal(a.buffer instanceof ArrayBuffer, source instanceof ArrayBuffer);
    const target = new Workbook();
    target.model = model;
    const shared = target.getImage(left).buffer;
    assert.equal(shared, target.getImage(right).buffer);
    assert.notEqual(shared, a.buffer);
    bytes(shared)[13] = 77;
    assert.deepEqual(
      target.media.map((entry) => bytes(entry.buffer)[13]),
      [77, 77, 0],
    );
    assert.equal(bytes(a.buffer)[13], 0);
    assert.equal(bytes(source)[13], 0);
    const loaded = await new Workbook().xlsx.load(await target.xlsx.writeBuffer());
    assert.deepEqual(
      loaded.worksheets.flatMap((sheet) =>
        sheet.getImages().map((p) => loaded.getImage(p.imageId).buffer[13]),
      ),
      [77, 77, 0],
    );
    target.getImage(left).buffer = gif.slice();
    const after = target.model;
    assert.notEqual(after.media[0].buffer, after.media[1].buffer);
    assert.deepEqual(
      after.media.map((entry) => bytes(entry.buffer)[13]),
      [0, 77, 0],
    );
  }
});

test('media snapshots retain only the visible byte range and validate each registration before publishing', () => {
  const storage = new Uint8Array(png().length + 16).fill(9);
  const view = storage.subarray(8, -8);
  view.set(png());
  const book = new Workbook();
  book.addWorksheet();
  for (const buffer of [view, view, storage.subarray(8, -8)])
    book.addImage({ extension: 'png', buffer });
  const model = book.model;
  assert.equal(model.media[0].buffer, model.media[1].buffer);
  assert.notEqual(model.media[0].buffer, model.media[2].buffer);
  for (const { buffer } of model.media) {
    assert.equal(buffer.byteOffset, 0);
    assert.equal(buffer.buffer.byteLength, png().length);
    assert.deepEqual(buffer, png());
  }
  const held = book.getWorksheet();
  model.media[1].index = 9;
  assert.throws(() => {
    book.model = model;
  }, /index/);
  assert.equal(book.getWorksheet(), held);
  assert.equal(book.getImage(1).buffer, view);
  delete model.media[1].index;
  model.media[1].filename = 'unregistered.png';
  assert.throws(() => {
    book.model = model;
  }, /source/);
  assert.equal(book.getWorksheet(), held);
});

test('loaded media keeps the original part stem and ID through a detached model transfer', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const id = book.addImage({ extension: 'png', base64: tiny });
  sheet.addImage(id, 'A1:B2');
  sheet.addBackgroundImage(id);
  const parts = unzipSync(await book.xlsx.writeBuffer());
  parts['xl/media/Logo24.png'] = parts['xl/media/image1.png'];
  delete parts['xl/media/image1.png'];
  for (const path of Object.keys(parts).filter((p) => p.endsWith('.rels')))
    parts[path] = strToU8(strFromU8(parts[path]).replaceAll('image1.png', 'Logo24.png'));
  const loaded = await new Workbook().xlsx.load(zipSync(parts));
  const model = loaded.model;
  const restored = new Workbook();
  restored.model = model;
  model.media[0].buffer.fill(0);
  for (const copy of [loaded, restored]) {
    const output = copy.getWorksheet();
    const image = copy.getImage(output.getImages()[0].imageId);
    assert.equal(image.name, 'Logo24');
    assert.equal(image.index, 0);
    assert.deepEqual(image.buffer, png());
    assert.deepEqual(copy.media[output.getBackgroundImageId()], image);
    assert.deepEqual(copy.model.media, [image]);
  }
  const exported = unzipSync(await restored.xlsx.writeBuffer());
  assert.deepEqual(exported['xl/media/image1.png'], png());
  assert.equal(exported['xl/media/Logo24.png'], undefined);
  assert.equal(restored.getImage(0).name, 'image1');
  assert.equal(loaded.getImage(0).name, 'Logo24');
});

test('media model metadata cannot override image IDs or supply package paths', async () => {
  const book = new Workbook();
  book.addWorksheet();
  book.addImage({ extension: 'png', buffer: png() });
  for (const bad of [
    { index: 1 },
    { index: -1 },
    { name: '../external' },
    { name: 7 },
    { name: '' },
  ]) {
    const model = book.model;
    Object.assign(model.media[0], bad);
    assert.throws(() => {
      book.model = model;
    }, /image/i);
    assert.deepEqual(book.getImage(0).buffer, png());
  }
});

test('placement dimensions and links stay editable through load with independent model copies', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const id = book.addImage({ extension: 'png', buffer: png() });
  const ext = { width: 24, height: 12 };
  const hyperlinks = { hyperlink: 'https://example.org/before', tooltip: 'Before' };
  const tl = { row: 0, col: 0 };
  sheet.addImage(id, { tl, ext, hyperlinks });
  sheet.addImage(id, { tl, br: { col: 1, row: 1 }, hyperlinks });
  const [first, second] = sheet.getImages();
  assert.equal(first.range.ext, ext);
  assert.equal(first.range.hyperlinks, hyperlinks);
  assert.equal(second.range.hyperlinks, hyperlinks);
  const model = book.model;
  first.range.ext.width = 120;
  ext.height = 80;
  second.range.hyperlinks.hyperlink = 'https://example.org/changed?a=1&b=2';
  hyperlinks.tooltip = 'Updated & ready';
  const copy = new Workbook();
  copy.model = model;
  const original = copy.getWorksheet().getImages()[0].range;
  assert.deepEqual(original.ext, { width: 24, height: 12 });
  assert.equal(original.hyperlinks.tooltip, 'Before');
  original.hyperlinks.tooltip = 'Copy';
  assert.equal(model.worksheets[0].media[0].hyperlinks.tooltip, 'Before');
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const pictures = loaded.getWorksheet().getImages();
  assert.deepEqual(pictures[0].range.ext, ext);
  for (const { range } of pictures) assert.deepEqual(range.hyperlinks, hyperlinks);
  pictures[0].range.ext.width = 61;
  delete pictures[0].range.hyperlinks.tooltip;
  assert.equal(pictures[1].range.hyperlinks.tooltip, hyperlinks.tooltip);
  const again = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  const [edited] = again.getWorksheet().getImages();
  assert.equal(edited.range.ext.width, 61);
  assert.deepEqual(edited.range.hyperlinks, { hyperlink: hyperlinks.hyperlink });
});

test('picture models share sizes and links inside one transfer and keep anchors local', async () => {
  for (const standalone of [true, false]) {
    const book = new Workbook();
    const first = book.addWorksheet('One'),
      second = standalone ? first : book.addWorksheet('Two');
    const id = book.addImage({ extension: 'png', buffer: png() });
    const tl = { col: 0, row: 1 },
      ext = { width: 20, height: 30 };
    const hyperlinks = { hyperlink: 'https://example.test/', tooltip: 'Start' };
    first.addImage(id, { tl, ext, hyperlinks });
    first.addBackgroundImage(id);
    second.addImage(id, { tl, ext, hyperlinks });
    second.addImage(id, { tl, br: { col: 3, row: 4 }, hyperlinks });
    second.addImage(id, { tl, ext: { ...ext }, hyperlinks: { ...hyperlinks } });
    const model = standalone ? first.model : book.model;
    const sheets = standalone ? [model] : model.worksheets;
    const [a, b, c, d] = sheets.flatMap((s) => s.media.filter((m) => m.type === 'image'));
    assert.equal(a.range.ext, b.range.ext);
    assert.equal(a.hyperlinks, b.hyperlinks);
    assert.equal(a.hyperlinks, c.hyperlinks);
    assert.notEqual(a.range.tl, b.range.tl);
    assert.notEqual(a.range.ext, d.range.ext);
    assert.notEqual(a.hyperlinks, d.hyperlinks);
    assert.notEqual(a.range.ext, ext);
    assert.notEqual(a.hyperlinks, hyperlinks);
    a.range.ext.height = 44;
    c.hyperlinks.tooltip = 'Model';
    const copy = new Workbook();
    if (standalone) {
      copy.addImage({ extension: 'png', buffer: png() });
      copy.addWorksheet('One').model = model;
    } else copy.model = model;
    const [left, right, rectangle, separate] = copy.worksheets.flatMap((s) =>
      s.getImages().map((p) => p.range),
    );
    assert.equal(right.ext.height, 44);
    assert.equal(left.hyperlinks.tooltip, 'Model');
    left.ext.width = 77;
    left.tl.col = 1;
    rectangle.hyperlinks.tooltip = 'Edited';
    assert.equal(right.ext.width, 77);
    assert.equal(right.tl.col, 0);
    assert.equal(right.hyperlinks.tooltip, 'Edited');
    assert.equal(separate.ext.width, 20);
    assert.equal(separate.hyperlinks.tooltip, 'Start');
    assert.equal(a.range.ext.width, 20);
    assert.equal(a.hyperlinks.tooltip, 'Model');
    assert.equal(ext.height, 30);
    assert.equal(hyperlinks.tooltip, 'Start');
    const loaded = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    const pictures = loaded.worksheets.flatMap((s) => s.getImages());
    assert.deepEqual(
      pictures.map((p) => p.range.ext?.width),
      [77, 77, undefined, 20],
    );
    assert.deepEqual(
      pictures.map((p) => p.range.hyperlinks.tooltip),
      ['Edited', 'Edited', 'Edited', 'Start'],
    );
    assert.notEqual(pictures[0].range.ext, pictures[1].range.ext);
  }
});

test('shared picture getters run once per model and a bad later placement cannot replace the target', () => {
  const book = new Workbook();
  const id = book.addImage({ extension: 'png', buffer: png() });
  let widths = 0,
    tips = 0;
  const ext = {
    get width() {
      return ++widths;
    },
    height: 30,
  };
  const hyperlinks = {
    hyperlink: 'https://example.test/',
    get tooltip() {
      return 'Tip ' + ++tips;
    },
  };
  for (const name of ['One', 'Two'])
    book.addWorksheet(name).addImage(id, { tl: { col: 0, row: 1 }, ext, hyperlinks });
  widths = tips = 0;
  const target = new Workbook();
  const held = target.addWorksheet('Held');
  for (const index of [1, 2]) {
    const model = book.model;
    assert.deepEqual([widths, tips], [index, index]);
    const last = model.worksheets[1].media[0];
    assert.equal(last.range.ext.width, index);
    assert.equal(last.hyperlinks.tooltip, 'Tip ' + index);
    if (index === 1) last.range.ext = { width: -1, height: 30 };
    else last.hyperlinks = { hyperlink: 'https://example.test/', tooltip: 3 };
    assert.throws(() => {
      target.model = model;
    });
    assert.equal(target.getWorksheet(), held);
  }
});

test('late picture edits validate before model and XLSX capture and allow repair', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const id = book.addImage({ extension: 'png', buffer: png() });
  const ext = { width: 24, height: 12 };
  const hyperlinks = { hyperlink: 'https://example.org', tooltip: 'Report' };
  sheet.addImage(id, { tl: { row: 0, col: 0 }, ext, hyperlinks });
  for (const [target, key, bad] of [
    [ext, 'width', -1],
    [ext, 'height', Infinity],
    [ext, 'height', Number.MAX_SAFE_INTEGER],
    [ext, 'width', -0.00001],
    [hyperlinks, 'hyperlink', ''],
    [hyperlinks, 'hyperlink', 'https://example.org/\u0001invalid'],
    [hyperlinks, 'tooltip', 3],
  ]) {
    const prior = target[key];
    target[key] = bad;
    assert.throws(() => sheet.model);
    await assert.rejects(book.xlsx.writeBuffer());
    target[key] = prior;
  }
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().getImages()[0].range.ext, ext);
});

test('picture dimensions use only the two validated getter results for each capture', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const id = book.addImage({ extension: 'png', buffer: png() });
  let widths = 0,
    heights = 0;
  const ext = {
    get width() {
      return ++widths;
    },
    get height() {
      return ++heights * 2;
    },
    get ignored() {
      throw new Error('Unsupported property');
    },
  };
  sheet.addImage(id, { tl: { row: 0, col: 0 }, ext });
  assert.equal(sheet.getImages()[0].range.ext, ext);
  assert.deepEqual(sheet.model.media[0].range.ext, { width: 2, height: 4 });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().getImages()[0].range.ext, { width: 3, height: 6 });
  assert.deepEqual([widths, heights], [3, 3]);
});

test('edited registrations validate source and metadata, then recover without stale bytes', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const id = book.addImage({ extension: 'png', base64: tiny });
  sheet.addBackgroundImage(id);
  const entry = book.getImage(id);
  for (const [key, value] of [
    ['name', '../escape'],
    ['index', 1],
    ['extension', '../jpg'],
    ['type', 'drawing'],
    ['base64', 'bad!'],
    ['buffer', png()],
  ]) {
    const previous = entry[key];
    entry[key] = value;
    assert.throws(() => book.model);
    await assert.rejects(book.xlsx.writeBuffer());
    if (previous === undefined) delete entry[key];
    else entry[key] = previous;
  }
  const gif = 'R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==';
  entry.extension = 'gif';
  entry.base64 = gif;
  entry.name = 'metadata';
  const bytes = await book.xlsx.writeBuffer();
  assert.equal(entry.name, 'image1');
  const parts = unzipSync(bytes);
  assert.deepEqual(Buffer.from(parts['xl/media/image1.gif']), Buffer.from(gif, 'base64'));
  assert.equal(parts['xl/media/metadata.gif'], undefined);
  const loaded = await new Workbook().xlsx.load(bytes);
  const image = loaded.getImage(0);
  assert.equal(image, loaded.media[0]);
  image.extension = 'png';
  image.buffer = png();
  const copy = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  assert.deepEqual(copy.getImage(0).buffer, png());
});

test('imported and restored images cannot be converted into implicit file reads', async () => {
  const book = new Workbook();
  book.addWorksheet();
  book.addImage({ extension: 'png', buffer: png() });
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const restored = new Workbook();
  restored.model = book.model;
  for (const workbook of [book, loaded, restored]) {
    const image = workbook.getImage(0);
    delete image.buffer;
    image.filename = 'unregistered.png';
    assert.throws(() => workbook.model, /embedded|registered/);
    await assert.rejects(workbook.xlsx.writeBuffer(), /embedded|registered/);
  }
});

test('media capture uses validated fields once and ignores unrelated getters', async () => {
  const book = new Workbook();
  book.addWorksheet();
  const id = book.addImage({ extension: 'png', buffer: png() });
  const image = book.getImage(id);
  let reads = 0;
  Object.defineProperty(image, 'extension', {
    get() {
      return ++reads === 1 ? 'png' : '../bad';
    },
  });
  Object.defineProperty(image, 'ignored', {
    enumerable: true,
    get() {
      throw new Error('unused');
    },
  });
  const parts = unzipSync(await book.xlsx.writeBuffer());
  assert.equal(reads, 1);
  assert.deepEqual(parts['xl/media/image1.png'], png());
  await assert.rejects(book.xlsx.writeBuffer(), /format/);
});

test('live media array mutations cannot leave holes or dangling image IDs in a capture', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const image = { type: 'image', extension: 'png', buffer: png() };
  book.media.push(image);
  sheet.addBackgroundImage(0);
  delete book.media[0];
  assert.throws(() => book.model, /image/);
  await assert.rejects(book.xlsx.writeBuffer(), /image/);
  book.media.pop();
  assert.throws(() => sheet.model, /image/);
  await assert.rejects(book.xlsx.writeBuffer(), /image/);
  book.media.push(image);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getImage(0).buffer, png());
});

test('filename registrations capture the latest path and isolate concurrent byte edits', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'excelts-edit-'));
  try {
    const filename = join(dir, 'picture.png');
    await writeFile(filename, png());
    const book = new Workbook();
    book.addWorksheet();
    const file = book.addImage({ extension: 'png', filename: join(dir, 'unused.png') });
    book.getImage(file).filename = filename;
    const bytes = png().buffer;
    const next = book.addImage({ extension: 'png', buffer: bytes });
    assert.equal(book.getImage(next).buffer, bytes);
    const writing = book.xlsx.writeBuffer();
    new Uint8Array(bytes).fill(0);
    const parts = unzipSync(await writing);
    assert.deepEqual(parts['xl/media/image1.png'], png());
    assert.deepEqual(parts['xl/media/image2.png'], png());
    assert.deepEqual(new Uint8Array(book.model.media[next].buffer), new Uint8Array(bytes));
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('image handles expose their owner and accept complete placement models atomically', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Pictures');
  const first = book.addImage({ extension: 'png', buffer: png() });
  const second = book.addImage({ extension: 'png', buffer: png() });
  sheet.addImage(first, 'B2:D4');
  const [placed] = sheet.getImages();
  assert.equal(placed.worksheet, sheet);
  const before = placed.model;
  assert.deepEqual(before, sheet.model.media[0]);
  before.range.tl.nativeCol = 7;
  assert.equal(placed.range.tl.nativeCol, 1);
  const replacement = {
    type: 'image',
    imageId: second,
    range: { tl: { col: 2.5, row: 3 }, ext: { width: 50, height: 60 } },
    hyperlinks: { hyperlink: 'https://example.org/', tooltip: 'Logo' },
  };
  placed.model = replacement;
  assert.equal(placed, sheet.getImages()[0]);
  assert.equal(placed.imageId, second);
  assert.equal(placed.range.tl.col, 2.5);
  assert.equal(placed.range.tl.worksheet, sheet);
  assert.equal(placed.range.br, undefined);
  assert.equal(placed.range.hyperlinks.tooltip, 'Logo');
  const state = placed.model;
  assert.deepEqual(state, sheet.model.media[0]);
  state.range.ext.width = 99;
  state.hyperlinks.tooltip = 'Changed';
  assert.equal(placed.range.ext.width, 50);
  assert.equal(placed.range.hyperlinks.tooltip, 'Logo');
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const restored = copy.getWorksheet().getImages()[0];
  assert.equal(restored.worksheet, copy.getWorksheet());
  assert.equal(restored.range.ext.width, 50);
  assert.equal(restored.range.tl.col, 2.5);
  assert.equal(restored.range.hyperlinks.tooltip, 'Logo');
  restored.model = { type: 'image', imageId: restored.imageId, range: 'C4:E6' };
  assert.equal(restored.range.tl.col, 2);
  assert.equal(restored.range.br.row, 6);
  assert.equal(restored.range.ext, undefined);
});

test('rejected placement models preserve the previous picture ID and anchor handles', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Pictures');
  const imageId = book.addImage({ extension: 'png', buffer: png() });
  const other = book.addImage({ extension: 'png', buffer: png() });
  sheet.addImage(imageId, 'A1:B2');
  const [placed] = sheet.getImages();
  const held = placed.range;
  for (const input of [
    { type: 'background', imageId },
    { type: 'image', imageId: 999, range: 'C2:D3' },
    { type: 'image', imageId: other, range: { tl: { col: 2, row: 3 }, br: { col: 1, row: 2 } } },
    {
      type: 'image',
      imageId: other,
      range: { tl: { col: 0, row: 0 }, ext: { width: -1, height: 3 } },
    },
    {
      type: 'image',
      imageId: other,
      range: 'C2:D3',
      hyperlinks: { hyperlink: '' },
    },
  ]) {
    assert.throws(() => {
      placed.model = input;
    });
    assert.equal(placed.range, held);
    assert.equal(placed.imageId, imageId);
  }
  placed.model = { ...placed.model, imageId: other };
  assert.equal(placed.imageId, other);
});

test('a second end position is ignored in favor of the bottom right corner', async () => {
  const sheet = new Workbook().addWorksheet('Images');
  const imageId = sheet.workbook.addImage({ extension: 'png', buffer: png() });
  const size = { width: 15, height: 30 };
  sheet.addImage(imageId, { tl: { col: 0, row: 0 }, br: { col: 2, row: 2 }, ext: size });
  const [placed] = sheet.getImages();
  assert.equal(placed.range.ext, undefined);
  const snapshot = sheet.model;
  snapshot.media[0].range.ext = size;
  placed.model = snapshot.media[0];
  assert.equal(placed.range.br.col, 2);
  sheet.model = snapshot;
  assert.equal(sheet.getImages()[0].range.ext, undefined);
  const xml = strFromU8(
    unzipSync(await sheet.workbook.xlsx.writeBuffer())['xl/drawings/drawing1.xml'],
  );
  assert.match(xml, /<xdr:twoCellAnchor[^>]*>.*<xdr:to><xdr:col>2</);
  assert.doesNotMatch(xml, /<xdr:ext |oneCellAnchor/);
});

test('native corners without offsets start at the edges of their cells', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Images');
  const imageId = book.addImage({ extension: 'png', buffer: png() });
  sheet.addImage(imageId, {
    tl: { nativeCol: 1, nativeRow: 2 },
    br: { nativeCol: 3, nativeRow: 4, nativeColOff: null },
  });
  const [placed] = sheet.getImages();
  const edge = { nativeColOff: 0, nativeRowOff: 0 };
  assert.deepEqual(placed.range.tl.model, { nativeCol: 1, nativeRow: 2, ...edge });
  assert.deepEqual(placed.range.br.model, { nativeCol: 3, nativeRow: 4, ...edge });
  const xml = strFromU8(unzipSync(await book.xlsx.writeBuffer())['xl/drawings/drawing1.xml']);
  assert.match(xml, /<xdr:from><xdr:col>1<\/xdr:col><xdr:colOff>0</);
});

test('other media types and extension cases survive a load and save', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const types = {
    PNG: 'image/png',
    png: 'image/png',
    jpg: 'image/jpeg',
    emf: 'image/x-emf',
    wmf: 'image/x-wmf',
    bmp: 'image/bmp',
    svg: 'image/svg+xml',
    tif: 'image/tiff',
  };
  const extensions = Object.keys(types);
  for (const extension of extensions)
    sheet.addImage(book.addImage({ extension, base64: 'data:image/x;base64,aW1hZ2U=' }), 'A1:B2');
  sheet.addImage(0, {
    tl: { col: 0, row: 0 },
    ext: { width: 10, height: 10 },
    editAs: 'absolute',
  });
  let copy = book;
  for (let pass = 0; pass < 2; pass++) {
    const bytes = await copy.xlsx.writeBuffer();
    const parts = unzipSync(bytes);
    const contentTypes = strFromU8(parts['[Content_Types].xml']);
    for (const [i, extension] of extensions.entries()) {
      assert.deepEqual(parts[`xl/media/image${i + 1}.${extension}`], strToU8('image'));
      const key = extension.toLowerCase();
      assert.equal(
        contentTypes.split(`Extension="${key}" ContentType="${types[extension]}"`).length,
        2,
      );
    }
    assert.match(
      strFromU8(parts['xl/drawings/drawing1.xml']),
      /<xdr:twoCellAnchor editAs="absolute">/,
    );
    copy = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(
      copy.media.map((image) => [image.name, image.extension]),
      extensions.map((extension, i) => ['image' + (i + 1), extension]),
    );
    assert.equal(copy.getWorksheet().getImages().at(-1).range.editAs, 'absolute');
  }
});

test('a picture narrower than a clamped column offset keeps its cell anchors', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getColumn(1).width = 1;
  const id = book.addImage({ extension: 'png', buffer: png() });
  const range = {
    tl: { nativeCol: 0, nativeColOff: 20000, nativeRow: 0, nativeRowOff: 0 },
    br: { nativeCol: 0, nativeColOff: 30000, nativeRow: 1, nativeRowOff: 0 },
  };
  sheet.addImage(id, range);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().getImages()[0].range.br.model, range.br);
});

test('unset placement settings and address corners are accepted', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  const id = book.addImage({ extension: 'png', buffer: Buffer.from([1, 2, 3]) });
  const ext = { width: 10, height: 10 };
  sheet.addImage(id, 'B2:D5');
  sheet.addImage(id, { tl: 'B2', br: 'D5', hyperlinks: null, editAs: null });
  sheet.addImage(id, { tl: 'B2', br: null, ext, editAs: '' });
  const [range, corners, sized] = sheet.getImages().map((image) => image.model.range);
  assert.deepEqual(corners, range);
  assert.deepEqual(sized.tl, range.tl);
  assert.equal(sized.editAs, 'oneCell');
  for (const tl of ['', 'B', 'B2:C3'])
    assert.throws(() => sheet.addImage(id, { tl, br: 'D5' }), undefined, tl);
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(loaded.worksheets[0].getImages().length, 3);
});
