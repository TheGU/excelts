import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

function setup() {
  const sheet = new Workbook().addWorksheet('Source');
  return { sheet, Column: sheet.getColumn(1).constructor };
}

test('column conversion treats default columns as gaps and retains the first style by identity', () => {
  const { sheet, Column } = setup();
  assert.equal(Column.toModel(), undefined);
  assert.equal(Column.toModel(sheet.columns), undefined);
  assert.equal(Column.fromModel(sheet, null), null);
  assert.equal(Column.fromModel(sheet, []), null);
  for (const n of [2, 3, 5]) {
    const column = sheet.getColumn(n);
    column.width = 14;
    column.style = { font: { bold: true } };
  }
  sheet.getColumn(3).key = 'sku';
  sheet.getColumn(3).header = 'SKU';
  sheet.getColumn(5).outlineLevel = 2;
  const ranges = Column.toModel(sheet.columns);
  assert.deepEqual(
    ranges.map((c) => [c.min, c.max, c.width, c.outlineLevel, c.collapsed]),
    [
      [2, 3, 14, 0, false],
      [5, 5, 14, 2, true],
    ],
  );
  assert.equal(ranges[0].style, sheet.getColumn(2).style);
  assert.equal(Object.hasOwn(ranges[0], 'key'), false);
  assert.equal(Object.hasOwn(ranges[0], 'header'), false);
  assert.equal(sheet.model.cols[2].key, 'sku');
  assert.equal(sheet.getCell('C1').value, 'SKU');
});

test('hidden columns compare against the normalized width and default widths stay implicit in gaps', () => {
  const { sheet, Column } = setup();
  for (const n of [2, 3, 4]) sheet.getColumn(n).hidden = true;
  sheet.getColumn(4).width = 9;
  const ranges = Column.toModel(sheet.columns);
  assert.deepEqual(
    ranges.map((c) => [c.min, c.max, c.width, c.isCustomWidth]),
    [
      [2, 2, 9, false],
      [3, 4, 9, false],
    ],
  );
  const columns = Column.fromModel(sheet, ranges);
  assert.deepEqual(
    columns.map((c) => c.width),
    [undefined, 9, 9, 9],
  );
  assert.deepEqual(
    columns.map((c) => c.hidden),
    [false, true, true, true],
  );
});

test('column expansion sorts a copy, fills gaps and shares styles without binding its columns', () => {
  const { sheet, Column } = setup();
  sheet.getColumn(1).width = 17;
  const style = { font: { italic: true } };
  const ranges = Object.freeze([
    { min: 5, max: 5, width: 21, hidden: true },
    { min: 2, max: 3, style, width: 13 },
  ]);
  const columns = Column.fromModel(sheet, ranges);
  assert.deepEqual(
    columns.map((c) => [c.number, c.width]),
    [
      [1, undefined],
      [2, 13],
      [3, 13],
      [4, undefined],
      [5, 21],
    ],
  );
  assert.ok(columns.every((c) => c.worksheet === sheet));
  assert.equal(columns[1].style, style);
  assert.equal(columns[2].style, style);
  columns[1].font.bold = true;
  assert.equal(columns[2].font.bold, true);
  assert.equal(sheet.columns.length, 1);
  assert.equal(sheet.getColumn(1).width, 17);
  assert.deepEqual(
    ranges.map((c) => c.min),
    [5, 2],
  );
});

test('column ranges reject invalid bounds and overlaps without expanding or mutating the sheet', () => {
  const { sheet, Column } = setup();
  for (const [min, max] of [
    [0, 1],
    [1, 16385],
    [2, 1],
    [2.5, 3],
    [1, Infinity],
  ]) {
    assert.throws(() => Column.fromModel(sheet, [{ min, max }]), RangeError);
  }
  assert.throws(
    () =>
      Column.fromModel(sheet, [
        { min: 3, max: 4 },
        { min: 1, max: 3 },
      ]),
    RangeError,
  );
  assert.throws(() => Column.fromModel(sheet, [{ min: 1, max: 2, width: -1 }]), RangeError);
  assert.throws(() => Column.toModel(Array(16385)), RangeError);
  assert.equal(sheet.columns.length, 1);
  const end = Column.fromModel(sheet, [{ min: 16384, max: 16384, width: 12 }]);
  assert.equal(end.at(-1).letter, 'XFD');
  assert.deepEqual(
    Column.toModel(end).map((c) => c.min),
    [16384],
  );
});

test('range inputs are sampled once even when spanning multiple columns', () => {
  const { sheet, Column } = setup();
  const reads = [];
  const range = {};
  for (const [key, value] of Object.entries({
    min: 1,
    max: 3,
    hidden: true,
    width: 13,
    outlineLevel: 1,
    style: { numFmt: '0.0' },
  })) {
    Object.defineProperty(range, key, {
      get() {
        reads.push(key);
        return value;
      },
    });
  }
  const columns = Column.fromModel(sheet, [range]);
  assert.equal(columns[2].numFmt, '0.0');
  assert.deepEqual(reads.sort(), ['hidden', 'max', 'min', 'outlineLevel', 'style', 'width']);
});
