import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';

const definitions = () => [
  { header: 'Region', key: 'region', width: 14 },
  {
    header: '2026',
    children: [
      { header: 'Q1', key: 'q1' },
      { header: 'Q2', key: 'q2' },
    ],
  },
];
const make = () => {
  const book = new Workbook();
  return { book, sheet: book.addWorksheet('Data') };
};
const grid = (sheet, rows, cols) =>
  Array.from({ length: rows }, (_, r) =>
    Array.from({ length: cols }, (_, c) => sheet.findCell(r + 1, c + 1)?.value ?? null),
  );
const merges = (sheet) => [...sheet.model.merges].sort();
const state = (sheet) => JSON.stringify(sheet.model);

test('groups write merged header rows above their columns', async () => {
  const { book, sheet } = make();
  sheet.columns = definitions();
  assert.deepEqual(merges(sheet), ['A1:A2', 'B1:C1']);
  assert.deepEqual(grid(sheet, 2, 3), [
    ['Region', '2026', '2026'],
    ['Region', 'Q1', 'Q2'],
  ]);
  assert.equal(sheet.getCell('A2').master, sheet.getCell('A1'));
  assert.deepEqual(
    sheet.columns.map((column) => column.header),
    ['Region', ['2026', 'Q1'], ['2026', 'Q2']],
  );
  assert.equal(sheet.getColumn(1).width, 14);
  const row = sheet.addRow({ region: 'North', q1: 10, q2: 12 });
  assert.equal(row.number, 3);
  assert.deepEqual(grid(sheet, 3, 3)[2], ['North', 10, 12]);

  const before = state(sheet);
  sheet.columns = sheet.columns;
  assert.equal(state(sheet), before);
  sheet.columns = definitions();
  assert.deepEqual(merges(sheet), ['A1:A2', 'B1:C1']);
  assert.deepEqual(grid(sheet, 3, 3)[2], ['North', 10, 12]);

  const copies = new Workbook();
  copies.model = book.model;
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const copy of [copies, loaded]) {
    const other = copy.getWorksheet('Data');
    assert.deepEqual(merges(other), ['A1:A2', 'B1:C1']);
    assert.deepEqual(grid(other, 3, 3), grid(sheet, 3, 3));
  }
  assert.deepEqual(copies.getWorksheet('Data').getColumn(2).header, ['2026', 'Q1']);
  const target = make().sheet;
  target.model = { ...sheet.model, name: 'Data' };
  assert.deepEqual(merges(target), ['A1:A2', 'B1:C1']);
  assert.deepEqual(target.getColumn(3).header, ['2026', 'Q2']);
});

test('levels, list headers, single leaves and columns without a header', () => {
  const { sheet } = make();
  sheet.columns = [
    { key: 'plain' },
    { header: ['List', 'Low'] },
    {
      header: 'Top',
      children: [{ header: 'Short' }, { header: 'Mid', children: [{ header: ['a', 'b'] }, {}] }],
    },
    { header: 'Solo', children: [{ header: 'Only' }] },
  ];
  assert.deepEqual(grid(sheet, 4, 6), [
    [null, 'List', 'Top', 'Top', 'Top', 'Solo'],
    [null, 'Low', 'Short', 'Mid', 'Mid', 'Only'],
    [null, 'Low', 'Short', 'a', null, 'Only'],
    [null, 'Low', 'Short', 'b', null, 'Only'],
  ]);
  assert.deepEqual(merges(sheet), ['B2:B4', 'C1:E1', 'C2:C4', 'D2:E2', 'F2:F4']);
  assert.deepEqual(
    sheet.columns.map((column) => column.header),
    [
      undefined,
      ['List', 'Low'],
      ['Top', 'Short'],
      ['Top', 'Mid', 'a', 'b'],
      ['Top', 'Mid'],
      ['Solo', 'Only'],
    ],
  );
  const before = state(sheet);
  sheet.columns = sheet.columns;
  assert.equal(state(sheet), before);
});

test('flat list headers stay unmerged', () => {
  const { sheet } = make();
  sheet.columns = [{ header: ['a', 'b'] }, { header: 'c' }, { header: 'd', children: null }];
  assert.deepEqual(merges(sheet), []);
  assert.deepEqual(grid(sheet, 2, 3), [
    ['a', 'c', 'd'],
    ['b', null, null],
  ]);
});

// As the leaves of a tree table have it. ExcelJS does not look at the field.
test('a column with an empty list of children is an ordinary one', () => {
  const { sheet } = make();
  sheet.columns = [
    { header: 'A', key: 'a', width: 7, children: [] },
    { header: 'B', key: 'b' },
  ];
  assert.deepEqual(grid(sheet, 1, 2), [['A', 'B']]);
  assert.deepEqual([sheet.getColumn('a').number, sheet.getColumn('a').width], [1, 7]);
  sheet.columns = [{ header: 'G', children: [{ header: 'x', key: 'x', children: [] }, {}] }];
  assert.deepEqual(merges(sheet), ['A1:B1']);
  assert.equal(sheet.getColumn('x').number, 1);
});

test('the merged cell keeps the style of its master', () => {
  const { sheet } = make();
  sheet.columns = [
    { header: 'G', children: [{ header: 'x', style: { font: { bold: true } } }, { header: 'y' }] },
  ];
  assert.deepEqual(sheet.getCell('A1').font, { bold: true });
  assert.deepEqual(sheet.getCell('B1').font, { bold: true });
  assert.equal(sheet.getCell('B2').font, undefined);
});

test('invalid definitions and merge conflicts change nothing', () => {
  const cycle = { header: 'c', children: [] };
  cycle.children.push({ header: 'd', children: [cycle] });
  let shared = { header: 'leaf' };
  for (let i = 0; i < 40; i++) shared = { header: 'g', children: [shared, shared] };
  const wide = { header: 'w', children: Array.from({ length: 16385 }, () => ({})) };
  const group = (extra) => ({ header: 'g', children: [{ header: 'x' }], ...extra });
  const cases = [
    [TypeError, group({ key: 'k' })],
    [TypeError, group({ width: 3 })],
    [TypeError, group({ style: {} })],
    [TypeError, group({ hidden: false })],
    [TypeError, group({ outlineLevel: 1 })],
    [TypeError, { children: [{}] }],
    [TypeError, { header: 1, children: [{}] }],
    [TypeError, { header: 'g', children: 'x' }],
    [TypeError, { header: 'g', children: [null] }],
    [TypeError, cycle],
    [RangeError, shared],
    [RangeError, wide],
    [RangeError, { header: 'g', children: [{ header: 'x' }, { width: 999 }] }],
  ];
  const { sheet } = make();
  sheet.getCell('A1').value = 'old';
  sheet.getCell('A5').value = 'data';
  const before = state(sheet);
  for (const [type, definition] of cases) {
    assert.throws(
      () => (sheet.columns = [{ header: 'first', style: { font: { bold: true } } }, definition]),
      type,
    );
    assert.equal(state(sheet), before);
  }

  for (const range of ['A2:A3', 'B1:B2', 'C1:D1', 'B2:C2', 'A1']) {
    const { sheet } = make();
    sheet.mergeCells(range);
    const before = state(sheet);
    assert.throws(
      () => (sheet.columns = definitions()),
      new RegExp(`merge.*${range.split(':')[0]}`, 'i'),
    );
    assert.equal(state(sheet), before);
  }
  const outside = make().sheet;
  outside.mergeCells('D1:E1');
  outside.mergeCells('A3:B3');
  outside.columns = definitions();
  assert.equal(outside.model.merges.length, 4);

  const changed = make().sheet;
  changed.columns = definitions();
  const full = state(changed);
  assert.throws(() => (changed.columns = definitions().slice(1)), /merge/i);
  assert.equal(state(changed), full);

  const table = make().sheet;
  table.addTable({ name: 'T', ref: 'B1', columns: [{ name: 'a' }, { name: 'b' }], rows: [] });
  const tabled = state(table);
  assert.throws(() => (table.columns = definitions()), /table/i);
  assert.equal(state(table), tabled);
});

test('a deep chain of groups does not overflow the stack', () => {
  let deep = { header: 'leaf' };
  for (let i = 1; i < 20_000; i++) deep = { header: 'g', children: [deep] };
  const { sheet } = make();
  sheet.columns = [deep];
  assert.equal(sheet.getCell(20_000, 1).value, 'leaf');
  assert.equal(sheet.getColumn(1).headerCount, 20_000);
});

test('the streaming writer takes groups until the header rows are committed', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Data');
  sheet.columns = definitions();
  sheet.addRow({ region: 'North', q1: 10, q2: 12 }).commit();
  assert.throws(() => (sheet.columns = definitions()), /committed/);
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet('Data');
  assert.deepEqual(merges(copy), ['A1:A2', 'B1:C1']);
  assert.deepEqual(grid(copy, 3, 3), [
    ['Region', '2026', '2026'],
    ['Region', 'Q1', 'Q2'],
    ['North', 10, 12],
  ]);
  assert.equal(copy.getColumn(1).width, 14);
});
