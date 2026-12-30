import test from 'node:test';
import assert from 'node:assert/strict';
import { strFromU8, unzipSync } from 'fflate';
import { Anchor, Workbook, stream } from '@thegu/excelts';

test('fractional anchors convert to native coordinates and back', () => {
  const sheet = new Workbook().addWorksheet();
  const anchor = new Anchor(sheet, { col: 1.5, row: 2.5 });
  assert.deepEqual(anchor.model, {
    nativeCol: 1,
    nativeRow: 2,
    nativeColOff: 304800,
    nativeRowOff: 95250,
  });
  assert.equal(anchor.col, 1.5);
  assert.equal(anchor.row, 2.5);
});

test('anchors use defined column widths and row heights', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getColumn(1).width = 20;
  sheet.getRow(1).height = 32;
  const anchor = new Anchor(sheet, { col: 0.5, row: 0.5 });
  assert.equal(anchor.nativeColOff, 666750);
  assert.equal(anchor.nativeRowOff, 203200);
});

test('a picture is placed by the column width that the file states', async () => {
  const styled = { style: { numFmt: '0.00' } };
  for (const [fallback, definition, width, offset] of [
    [20, { header: 'Id' }, undefined, 666750],
    [20, undefined, undefined, 666750],
    [20, { header: 'Id', ...styled }, '20', 666750],
    [20, { width: 9 }, '9', 300037],
    [20, { width: 30 }, '30', 1000125],
    [undefined, { header: 'Id' }, undefined, 304800],
    [undefined, styled, '9', 300037],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('S', { properties: { defaultColWidth: fallback } });
    if (definition) sheet.columns = [definition];
    assert.equal(new Anchor(sheet, { col: 0.5, row: 0 }).nativeColOff, offset);
    const files = unzipSync(await book.xlsx.writeBuffer());
    const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
    assert.equal(/<col [^>]*width="([^"]*)"/.exec(xml)?.[1], width);
  }
});

test('native anchor positions validate integer offsets and grid bounds', () => {
  const sheet = new Workbook().addWorksheet();
  assert.throws(
    () => new Anchor(sheet, { nativeCol: 0, nativeRow: 0, nativeColOff: -1, nativeRowOff: 0 }),
    RangeError,
  );
  assert.throws(() => new Anchor(sheet, { col: 16385, row: 0 }), RangeError);
  assert.throws(() => new Anchor(sheet, { col: 0, row: Number.NaN }), RangeError);
});

test('a very narrow column still has a finite anchor position', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getColumn(1).width = 0.00001;
  const anchor = new Anchor(sheet, { col: 0, row: 0 });
  assert.equal(anchor.col, 0);
});

test('public anchors use the origin or independent fractional and native positions without a sheet', () => {
  const origin = { nativeCol: 0, nativeRow: 0, nativeColOff: 0, nativeRowOff: 0 };
  for (const anchor of [new Anchor(), new Anchor(undefined), new Anchor({})]) {
    assert.deepEqual(anchor.model, origin);
    assert.equal(anchor.worksheet, undefined);
  }
  const position = { col: 1.5, row: 2.25 };
  const a = new Anchor(position);
  position.row = 4;
  assert.deepEqual(a.model, {
    nativeCol: 1,
    nativeRow: 2,
    nativeColOff: 304800,
    nativeRowOff: 47625,
  });
  const b = new Anchor(a.model);
  assert.deepEqual([b.col, b.row], [1.5, 2.25]);
  assert.deepEqual(new Anchor(a).model, b.model);
  assert.ok(Object.isFrozen(a));
  assert.deepEqual(new Anchor({ nativeCol: 2, nativeRow: 3 }).model, {
    ...origin,
    nativeCol: 2,
    nativeRow: 3,
  });
  for (const invalid of [
    { col: 2 },
    { row: 2 },
    { nativeCol: 1 },
    { col: NaN, row: 1 },
    { nativeCol: 1, nativeRow: 3, nativeColOff: -1 },
    { foo: 'A1' },
    null,
    'A1',
  ]) {
    assert.throws(() => new Anchor(invalid));
  }
});

test('standalone anchors retain native offsets when attached to a resized sheet', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.getColumn(1).width = 40;
  sheet.getRow(1).height = 12;
  const id = book.addImage({ extension: 'png', base64: 'aW1hZ2U=' });
  const origin = new Anchor({ col: 0.25, row: 0.5 });
  sheet.addImage(id, { tl: origin, br: new Anchor({ col: 2, row: 3 }) });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const target of [sheet, copy.getWorksheet()]) {
    const { tl, br } = target.getImages()[0].range;
    assert.equal(tl.worksheet, target);
    assert.deepEqual(tl.model, origin.model);
    assert.equal(tl.col, 152400 / 2667000);
    assert.equal(tl.row, 0.625);
    assert.deepEqual([br.col, br.row], [2, 3]);
  }
});

test('placed anchors retain live fractional and native edits across model and XLSX transfers', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Positions');
  const id = book.addImage({ extension: 'png', base64: 'aW1hZ2U=' });
  sheet.addImage(id, 'A1:F9');
  const { tl, br } = sheet.getImages()[0].range;
  const original = sheet.model;
  assert.equal(sheet.getImages()[0].range.tl, tl);
  sheet.getColumn(2).width = 20;
  sheet.getRow(3).height = 32;
  tl.col = 1.5;
  tl.row = 2.25;
  assert.deepEqual(tl.model, {
    nativeCol: 1,
    nativeRow: 2,
    nativeColOff: 666750,
    nativeRowOff: 101600,
  });
  tl.nativeColOff = 333375;
  tl.nativeRowOff = 101600;
  assert.deepEqual([tl.col, tl.row], [1.25, 2.25]);
  br.nativeCol = 7;
  br.nativeRow = 10;
  assert.equal(original.media[0].range.tl.nativeCol, 0);
  const model = book.model;
  const restored = new Workbook();
  restored.model = model;
  const reloaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const copy of [restored, reloaded]) {
    const range = copy.getWorksheet().getImages()[0].range;
    assert.deepEqual(range.tl.model, tl.model);
    assert.deepEqual(range.br.model, br.model);
    range.tl.col = 0;
    assert.equal(tl.col, 1.25);
  }
});

test('anchor replacement and invalid edits are atomic and do not share native fields', () => {
  const point = new Anchor({ col: 1, row: 2 });
  const replacement = { nativeCol: 2, nativeRow: 3, nativeColOff: 4567, nativeRowOff: 8901 };
  point.model = replacement;
  const saved = point.model;
  assert.deepEqual({ ...point }, { worksheet: undefined, ...saved });
  replacement.nativeCol = 7;
  point.model.nativeRow = 5;
  for (const [field, value] of [
    ['col', NaN],
    ['row', Infinity],
    ['col', -1],
    ['nativeRow', 2.1],
    ['nativeCol', 16384],
    ['nativeRow', 1048576],
    ['nativeColOff', -1],
    ['nativeRowOff', Number.MAX_SAFE_INTEGER + 1],
    ['model', { ...saved, nativeCol: 9, nativeRowOff: -1 }],
    ['model', {}],
  ]) {
    assert.throws(() => {
      point[field] = value;
    }, RangeError);
    assert.deepEqual(point.model, saved);
  }
  point.col = 16384;
  point.row = 1048576;
  assert.deepEqual(point.model, {
    nativeCol: 16384,
    nativeRow: 1048576,
    nativeColOff: 0,
    nativeRowOff: 0,
  });
  assert.throws(() => {
    point.nativeColOff = 1;
  }, RangeError);
  assert.throws(() => {
    point.nativeRowOff = 1;
  }, RangeError);
});

test('invalid edited placements fail at model capture and export and can be repaired', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const id = book.addImage({ extension: 'png', base64: 'aW1hZ2U=' });
  const input = new Anchor({ col: 1, row: 2 });
  sheet.addImage(id, { tl: input, br: { col: 5, row: 6 } });
  sheet.addImage(id, { tl: input, ext: { width: 12, height: 8 } });
  input.col = 4;
  const [rect, fixed] = sheet.getImages();
  assert.equal(rect.range.tl.col, 1);
  rect.range.tl.col = 6;
  assert.throws(() => book.model, /rectangle/);
  await assert.rejects(book.xlsx.writeBuffer(), /rectangle/);
  rect.range.br.col = 7;
  assert.equal(fixed.range.tl.col, 1);
  fixed.range.tl.row = 1048576;
  assert.throws(() => sheet.model, /outside/);
  await assert.rejects(book.xlsx.writeBuffer(), /outside/);
  fixed.range.tl.row = 3;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const [a, b] = copy.getWorksheet().getImages();
  assert.equal(a.range.tl.col, 6);
  assert.equal(a.range.br.col, 7);
  assert.equal(b.range.tl.row, 3);
});

test('anchor scales track live worksheet dimensions without allocating cells or rows', () => {
  const sheet = new Workbook().addWorksheet();
  const point = new Anchor(sheet, { col: 1.5, row: 2.5 });
  assert.deepEqual([point.colWidth, point.rowHeight], [609600, 190500]);
  assert.equal(sheet.rowCount, 0);
  assert.equal(sheet.columnCount, 0);
  sheet.getColumn(2).width = 12.5;
  sheet.getRow(3).height = 22;
  assert.deepEqual([point.colWidth, point.rowHeight], [828675, 279400]);
  point.col = 2;
  point.row = 3;
  assert.deepEqual([point.colWidth, point.rowHeight], [609600, 190500]);
  assert.equal(sheet.rowCount, 3);
  const outside = new Anchor({ col: 16384, row: 1048576 });
  assert.deepEqual([outside.colWidth, outside.rowHeight], [609600, 190500]);
});

test('worksheet replacement preserves the native anchor while changing its live scale', () => {
  const anchor = new Anchor({ col: 1.125, row: 2.25 });
  const native = anchor.model;
  const sheet = new Workbook().addWorksheet('Scale');
  anchor.worksheet = sheet;
  assert.equal(anchor.worksheet, sheet);
  assert.deepEqual({ ...anchor }, { worksheet: sheet, ...native });
  assert.ok(Object.isFrozen(anchor));
  assert.deepEqual([anchor.col, anchor.row], [1.125, 2.25]);
  assert.equal(sheet.rowCount, 0);
  assert.equal(sheet.columnCount, 0);
  sheet.getColumn(2).width = 20;
  sheet.getRow(3).height = 32;
  assert.deepEqual(anchor.model, native);
  // 0.125 of a default column is 76200 EMU, 0.25 of a default row 47625.
  const scaled = [1 + 76200 / 1333500, 2 + 47625 / 406400];
  assert.deepEqual([anchor.col, anchor.row], scaled);
  assert.throws(() => {
    anchor.worksheet = {};
  }, TypeError);
  assert.equal(anchor.worksheet, sheet);
  anchor.worksheet = undefined;
  assert.deepEqual([anchor.col, anchor.row], [1.125, 2.25]);
});

test('drawing and model bounds use the containing sheet even with another worksheet scale', async () => {
  const source = new Workbook(),
    sheet = source.addWorksheet('Picture');
  const target = new Workbook().addWorksheet('Scale');
  target.getColumn(2).width = 2;
  const imageId = source.addImage({ extension: 'png', buffer: Uint8Array.of(1) });
  sheet.addImage(imageId, { tl: { col: 1.25, row: 1 }, br: { col: 1.75, row: 3 } });
  const image = sheet.getImages()[0];
  const { tl, br } = image.range;
  tl.worksheet = target;
  assert.ok(tl.col > br.col);
  assert.equal(image.worksheet, sheet);
  assert.equal(image.model.range.tl.nativeColOff, 152400);
  const restored = new Workbook();
  restored.model = source.model;
  for (const copy of [restored, await new Workbook().xlsx.load(await source.xlsx.writeBuffer())]) {
    const owner = copy.getWorksheet(1);
    const bounds = owner.getImages()[0].range;
    assert.equal(bounds.tl.worksheet, owner);
    assert.equal(bounds.tl.col, 1.25);
    assert.equal(bounds.br.col, 1.75);
  }
  assert.equal(tl.worksheet, target);
  tl.worksheet = sheet;
  br.worksheet = target;
  br.col = 1.5;
  assert.ok(br.col > tl.col);
  assert.throws(() => image.model, /Invalid image rectangle/);
  assert.throws(() => source.model, /Invalid image rectangle/);
  await assert.rejects(source.xlsx.writeBuffer(), /Invalid image rectangle/);
  br.nativeColOff = 457200;
  await source.xlsx.writeBuffer();
});

function externalScale() {
  const rows = new Map();
  return {
    id: 1,
    name: 'Scale',
    state: 'visible',
    columns: null,
    findRow(n) {
      return rows.get(n);
    },
    getColumn() {
      throw new Error('must not allocate a column');
    },
    getRow() {
      throw new Error('must not allocate a row');
    },
    rows,
  };
}

test('external anchor scales use sparse dimensions and observe later edits', () => {
  const scale = externalScale();
  const a = new Anchor({ col: 1.125, row: 2.25 });
  const point = a.model;
  a.worksheet = scale;
  assert.equal(a.worksheet, scale);
  assert.deepEqual({ ...a }, { ...point, worksheet: scale });
  assert.deepEqual([a.col, a.row], [1.125, 2.25]);
  assert.equal(scale.columns, null);
  assert.equal(scale.rows.size, 0);
  scale.columns = [{}, { isCustomWidth: true, width: 20 }];
  scale.rows.set(3, { height: 32 });
  assert.deepEqual([a.col, a.row], [1 + 76200 / 1333500, 2 + 47625 / 406400]);
  a.col = 1.5;
  a.row = 2.5;
  assert.deepEqual([a.nativeColOff, a.nativeRowOff], [666750, 203200]);
  scale.columns[1].width = 40;
  scale.rows.get(3).height = 64;
  assert.deepEqual([a.col, a.row], [1.25, 2.25]);
  a.worksheet = undefined;
  assert.deepEqual([a.colWidth, a.rowHeight], [609600, 190500]);
});

test('invalid external dimensions cannot publish non-finite anchor offsets', () => {
  const scale = externalScale();
  const a = new Anchor({ col: 1.25, row: 2.5 });
  a.worksheet = scale;
  const point = a.model;
  for (const value of [0, -1, NaN, Infinity, '2']) {
    scale.columns = [{}, { isCustomWidth: true, width: value }];
    scale.rows.set(3, { height: value });
    assert.throws(() => {
      a.col = 1.5;
    }, RangeError);
    assert.throws(() => {
      a.row = 2.75;
    }, RangeError);
    assert.deepEqual(a.model, point);
  }
  for (const bad of [
    null,
    {},
    { ...scale, findRow: 3 },
    { ...scale, columns: {} },
    { ...scale, getColumn: undefined },
  ]) {
    assert.throws(() => {
      a.worksheet = bad;
    }, TypeError);
    assert.equal(a.worksheet, scale);
  }
});

const png = () =>
  Uint8Array.from(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==',
      'base64',
    ),
  );
const drawing = (bytes) => strFromU8(unzipSync(bytes)['xl/drawings/drawing1.xml']);
const corners = (xml) =>
  [
    ...xml.matchAll(
      /<xdr:(from|to)><xdr:col>(\d+)<\/xdr:col><xdr:colOff>(\d+)<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row><xdr:rowOff>(\d+)</g,
    ),
  ].map(([, , ...values]) => values.map(Number));

test('fractions use the column and row sizes the file states', () => {
  const sheet = new Workbook().addWorksheet();
  const half = (col, row) => {
    const { nativeColOff, nativeRowOff } = new Anchor(sheet, { col: col + 0.5, row: row + 0.5 });
    return [nativeColOff, nativeRowOff];
  };
  // Stored width 32.7109375 is 229 pixels, and 60 points are 762000 EMU.
  sheet.getColumn(1).width = 32.7109375;
  sheet.getRow(1).height = 60;
  assert.deepEqual(half(0, 0), [1090612, 381000]);
  // A column with only the default width of 9 has no record.
  sheet.getColumn(2).width = 9;
  assert.deepEqual(half(1, 1), [304800, 95250]);
  // A column stored only for its style states width 9, which is 63 pixels.
  sheet.getColumn(3).font = { bold: true };
  assert.equal(half(2, 0)[0], 300037);
  sheet.properties.defaultColWidth = 20;
  sheet.properties.defaultRowHeight = 30;
  assert.equal(half(3, 2)[0], 666750);
  assert.equal(half(3, 2)[1], 190500);
  // With a sheet default the width 9 of column B is written.
  assert.equal(half(1, 0)[0], 300037);
});

test('hidden columns and rows keep positions inside them, for old input too', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getColumn(1).width = 20;
  sheet.getColumn(1).hidden = true;
  sheet.getColumn(2).width = 0.05;
  sheet.getRow(1).height = 32;
  sheet.getRow(1).hidden = true;
  const id = book.addImage({ extension: 'png', buffer: png() });
  sheet.addImage(id, { tl: { col: 0, row: 0 }, br: { col: 0.5, row: 0.5 } });
  sheet.addImage(id, { tl: { col: 1, row: 0 }, br: { col: 1.5, row: 1 } });
  const [first] = sheet.getImages();
  assert.deepEqual(first.range.br.model, {
    nativeCol: 0,
    nativeRow: 0,
    nativeColOff: 666750,
    nativeRowOff: 203200,
  });
  assert.deepEqual([first.range.br.col, first.range.br.row], [0.5, 0.5]);
  const bytes = await book.xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes);
  assert.deepEqual(corners(drawing(await copy.xlsx.writeBuffer())), corners(drawing(bytes)));
});

test('a sized picture that moves or resizes differently is saved between two cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getColumn(2).hidden = true;
  sheet.getColumn(3).width = 20;
  sheet.getRow(2).height = 30;
  sheet.getRow(3).hidden = true;
  sheet.mergeCells('A1:C2');
  const id = book.addImage({ extension: 'png', buffer: png() });
  const ext = { width: 100, height: 70 };
  for (const editAs of ['absolute', 'twoCell', 'oneCell'])
    sheet.addImage(id, { tl: { col: 0.5, row: 0 }, ext, editAs });
  // Sizes changed after adding count, as the file states them.
  const bytes = await book.xlsx.writeBuffer();
  const xml = drawing(bytes);
  assert.match(xml, /<xdr:twoCellAnchor editAs="absolute">/);
  assert.match(xml, /<xdr:twoCellAnchor editAs="twoCell">/);
  assert.match(xml, /<xdr:oneCellAnchor><xdr:from>/);
  // 100 by 70 pixels: 32 remain in column A, 68 in C. Row 1 is 20 pixels,
  // row 2 40, row 3 hidden, so 10 remain in row 4.
  const from = [0, 304800, 0, 0];
  const to = [2, 647700, 3, 95250];
  assert.deepEqual(corners(xml), [from, to, from, to, from]);
  const copy = await new Workbook().xlsx.load(bytes);
  const [moved] = copy.getWorksheet().getImages();
  assert.equal(moved.range.editAs, 'absolute');
  assert.equal(moved.range.ext, undefined);
  assert.equal(drawing(await copy.xlsx.writeBuffer()), xml);
});

test('a sized picture stops at the edge of the sheet and skips a hidden first cell', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getColumn(1).hidden = true;
  const id = book.addImage({ extension: 'png', buffer: png() });
  const at = (tl) => sheet.addImage(id, { tl, ext: { width: 70, height: 30 }, editAs: 'absolute' });
  at({ col: 0.5, row: 0 });
  at({ col: 16383.5, row: 1048575.5 });
  const [hidden, hiddenTo, edge, edgeTo] = corners(drawing(await book.xlsx.writeBuffer()));
  assert.deepEqual(hiddenTo, [2, 57150, hidden[2] + 1, 95250]);
  assert.deepEqual(edgeTo, [16383, 609600, 1048575, 190500]);
  assert.equal(edge[0], 16383);
});

test('a streaming sheet places pictures by the sizes of committed rows', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Data');
  const id = writer.addImage({ extension: 'png', buffer: png() });
  for (let n = 1; n <= 6; n++) {
    const row = sheet.addRow([n]);
    if (n <= 3) row.height = 30;
    if (n === 4) row.hidden = true;
    row.commit();
  }
  const ext = { width: 10, height: 130 };
  sheet.addImage(id, { tl: { col: 0, row: 0.5 }, ext, editAs: 'twoCell' });
  sheet.addImage(id, { tl: { col: 0, row: 2.5 }, br: { col: 1, row: 5 } });
  sheet.commit();
  await writer.commit();
  const [from, to, later] = corners(drawing(writer.stream.read()));
  assert.deepEqual(from, [0, 0, 0, 190500]);
  // Three rows of 40 pixels from half of the first, one hidden, then 20 pixel rows.
  assert.deepEqual(to, [0, 95250, 5, 95250]);
  assert.deepEqual(later, [0, 0, 2, 190500]);
});

test('many sized pictures save quickly', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const id = book.addImage({ extension: 'png', buffer: png() });
  const started = performance.now();
  for (let n = 0; n < 5000; n++) {
    sheet.getRow(n + 1).height = 40;
    sheet.addImage(id, {
      tl: { col: 0.25, row: n },
      ext: { width: 40, height: 40 },
      editAs: 'absolute',
    });
  }
  await book.xlsx.writeBuffer();
  assert.ok(performance.now() - started < 20000);
});
