import test from 'node:test';
import assert from 'node:assert/strict';
import { Anchor, Workbook } from 'excelts';

test('fractional anchors convert to native coordinates and back', () => {
  const sheet = new Workbook().addWorksheet();
  const anchor = new Anchor(sheet, { col: 1.5, row: 2.5 });
  assert.deepEqual(anchor.model, {
    nativeCol: 1,
    nativeRow: 2,
    nativeColOff: 320000,
    nativeRowOff: 90000,
  });
  assert.equal(anchor.col, 1.5);
  assert.equal(anchor.row, 2.5);
});

test('anchors use defined column widths and row heights', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getColumn(1).width = 20;
  sheet.getRow(1).height = 32;
  const anchor = new Anchor(sheet, { col: 0.5, row: 0.5 });
  assert.equal(anchor.nativeColOff, 100000);
  assert.equal(anchor.nativeRowOff, 160000);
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
    nativeColOff: 320000,
    nativeRowOff: 45000,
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
    assert.equal(tl.col, 0.4);
    assert.equal(tl.row, 0.75);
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
    nativeColOff: 100000,
    nativeRowOff: 80000,
  });
  tl.nativeColOff = 75000;
  tl.nativeRowOff = 80000;
  assert.deepEqual([tl.col, tl.row], [1.375, 2.25]);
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
    assert.equal(tl.col, 1.375);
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
  rect.range.tl.col = 5;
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
  assert.equal(a.range.tl.col, 5);
  assert.equal(a.range.br.col, 7);
  assert.equal(b.range.tl.row, 3);
});

test('anchor scales track live worksheet dimensions without allocating cells or rows', () => {
  const sheet = new Workbook().addWorksheet();
  const point = new Anchor(sheet, { col: 1.5, row: 2.5 });
  assert.deepEqual([point.colWidth, point.rowHeight], [640000, 180000]);
  assert.equal(sheet.rowCount, 0);
  assert.equal(sheet.columnCount, 0);
  sheet.getColumn(2).width = 12.5;
  sheet.getRow(3).height = 22;
  assert.deepEqual([point.colWidth, point.rowHeight], [125000, 220000]);
  point.col = 2;
  point.row = 3;
  assert.deepEqual([point.colWidth, point.rowHeight], [640000, 180000]);
  assert.equal(sheet.rowCount, 3);
  const outside = new Anchor({ col: 16384, row: 1048576 });
  assert.deepEqual([outside.colWidth, outside.rowHeight], [640000, 180000]);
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
  assert.deepEqual([anchor.col, anchor.row], [1.4, 2.140625]);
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
  target.getColumn(2).width = 10;
  const imageId = source.addImage({ extension: 'png', buffer: Uint8Array.of(1) });
  sheet.addImage(imageId, { tl: { col: 1.25, row: 1 }, br: { col: 1.75, row: 3 } });
  const image = sheet.getImages()[0];
  const { tl, br } = image.range;
  tl.worksheet = target;
  assert.ok(tl.col > br.col);
  assert.equal(image.worksheet, sheet);
  assert.equal(image.model.range.tl.nativeColOff, 160000);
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
  br.nativeColOff = 480000;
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
  assert.deepEqual([a.col, a.row], [1.4, 2.140625]);
  a.col = 1.5;
  a.row = 2.5;
  assert.deepEqual([a.nativeColOff, a.nativeRowOff], [100000, 160000]);
  scale.columns[1].width = 40;
  scale.rows.get(3).height = 64;
  assert.deepEqual([a.col, a.row], [1.25, 2.25]);
  a.worksheet = undefined;
  assert.deepEqual([a.colWidth, a.rowHeight], [640000, 180000]);
});

test('invalid external dimensions cannot publish non-finite anchor offsets', () => {
  const scale = externalScale();
  const a = new Anchor({ col: 1.25, row: 2.5 });
  a.worksheet = scale;
  const point = a.model;
  for (const value of [0, -1, NaN, Infinity, '2', 500]) {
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
