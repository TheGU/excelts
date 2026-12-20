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
