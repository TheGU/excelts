import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { buffer } from 'node:stream/consumers';
import { Workbook, stream } from '@thegu/excelts';

const reload = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());
const solid = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
/** One column of values from row 2, with their original position beside them. */
const column = (values, book = new Workbook()) => {
  const sheet = book.addWorksheet('S');
  values.forEach((value, i) => {
    if (value !== null) sheet.getCell(i + 2, 1).value = value;
    sheet.getCell(i + 2, 2).value = i;
  });
  return sheet;
};
const read = (sheet, ref) =>
  ref.split(' ').map((address) => {
    const cell = sheet.findCell(address);
    return cell?.formula ?? cell?.value ?? null;
  });
const down = (sheet, col, count, top = 2) =>
  Array.from({ length: count }, (_, i) => sheet.findCell(top + i, col)?.value ?? null);
/** The original positions of the values after a sort. */
const order = (values, key = 'A', options, book) => {
  const sheet = column(values, book);
  sheet.sortRows(`A2:B${values.length + 1}`, key, options);
  return down(sheet, 2, values.length);
};
const sorted = (values, key, options) => order(values, key, options).map((i) => values[i]);
const text = (...values) => values;

test('kinds follow the order of Excel and blank cells stay last', () => {
  const error = { error: '#N/A' };
  const values = ['b', null, true, 10, error, new Date('2024-01-02'), false, -5, 'a', '', 45000];
  const ascending = [-5, 10, 45000, new Date('2024-01-02'), '', 'a', 'b', false, true, error, null];
  assert.deepEqual(sorted(values), ascending);
  assert.deepEqual(sorted(values, { column: 'A', descending: true }), [
    ...ascending.slice(0, -1).reverse(),
    null,
  ]);
});

test('dates and numbers share the serial numbers of the date system', () => {
  // 2024-01-01 is day 45292 in the default system and 43830 in the other one.
  const values = [45000, new Date('2024-01-01')];
  assert.deepEqual(order(values), [0, 1]);
  const book = new Workbook();
  book.properties.date1904 = true;
  assert.deepEqual(order(values, 'A', undefined, book), [1, 0]);
  // Day 60 is the leap day that only Excel has.
  assert.deepEqual(order([60, new Date('1900-03-01'), new Date('1900-02-28')]), [2, 0, 1]);
});

test('equal keys keep their order in both directions', () => {
  const values = [2, 'x', 1, 'X', 2, 1, { error: '#N/A' }, { error: '#REF!' }, null, null];
  assert.deepEqual(order(values), [2, 5, 0, 4, 1, 3, 6, 7, 8, 9]);
  assert.deepEqual(order(values, { column: 1, descending: true }), [6, 7, 1, 3, 0, 4, 2, 5, 8, 9]);
});

test('text compares without case unless the caller asks for it', () => {
  const values = text('b', 'B', 'a', 'A', 'ab', 'Aa', 'É', 'e', 'f', '10', '9', '_', 'ß', 'st');
  assert.deepEqual(
    sorted(values),
    text('_', '10', '9', 'a', 'A', 'Aa', 'ab', 'b', 'B', 'e', 'É', 'f', 'ß', 'st'),
  );
  assert.deepEqual(sorted(['A', 'a', 'B', 'b', 'aB', 'ab']), ['A', 'a', 'aB', 'ab', 'B', 'b']);
  assert.deepEqual(sorted(['A', 'a', 'B', 'b', 'aB', 'ab'], 'A', { caseSensitive: true }), [
    'a',
    'A',
    'ab',
    'aB',
    'b',
    'B',
  ]);
});

test('hyphens and apostrophes only decide between texts that are otherwise equal', () => {
  assert.deepEqual(sorted(['co-op', 'coop', 'coo', "co'op", 'cop', '-b', 'a', "'c", 'co--op']), [
    'a',
    '-b',
    "'c",
    'coo',
    'coop',
    "co'op",
    'co-op',
    'co--op',
    'cop',
  ]);
});

test('Chinese characters follow their code on every runtime', () => {
  // Node orders them by radical and Chrome by code. U+F9FE stands for the same letter as U+8336.
  const values = [
    '語',
    '中',
    'я',
    '一',
    '漢\ud840\udc00',
    '漢',
    'カ',
    '\ud840\udc00',
    '茶b',
    '\uf9fea',
  ];
  assert.deepEqual(sorted(values), [
    'я',
    'カ',
    '一',
    '中',
    '漢',
    '漢\ud840\udc00',
    '\uf9fea',
    '茶b',
    '語',
    '\ud840\udc00',
  ]);
});

test('a cell sorts by what it shows', () => {
  const rich = { richText: [{ text: 'b' }, { text: 'b', font: { bold: true } }] };
  const link = { text: 'bc', hyperlink: 'https://example.com/a' };
  const linked = { text: 5, hyperlink: 'https://example.com/z' };
  const formula = { formula: '$Z$1', result: 'ba' };
  const linkedFormula = {
    formula: '$Z$1',
    result: 'bd',
    text: 'bd',
    hyperlink: 'https://a.example',
  };
  const json = { name: 'x' };
  assert.deepEqual(
    order(['c', linkedFormula, link, rich, formula, linked, json, { formula: '$Z$1', result: 7 }]),
    [5, 7, 6, 4, 3, 2, 1, 0],
  );
  const sheet = column([]);
  sheet.getCell('A2').value = { formula: 'C2', shareType: 'shared', ref: 'A2:A4', result: 3 };
  sheet.getCell('A3').value = { sharedFormula: 'A2', result: 1 };
  sheet.getCell('A4').value = { sharedFormula: 'A2', result: { error: '#N/A' } };
  sheet.sortRows('A2:A4', 'A');
  assert.deepEqual(
    [2, 3, 4].map((row) => sheet.getCell(row, 1).result),
    [1, 3, { error: '#N/A' }],
  );
  assert.deepEqual(read(sheet, 'A2 A3 A4'), ['C2', 'C3', 'C4']);
});

test('several keys can be letters, numbers and column keys', () => {
  const sheet = new Workbook().addWorksheet('S');
  sheet.columns = [{ key: 'city' }, { key: 'units' }, { key: 'B' }];
  const rows = [
    ['Rome', 2, 'x'],
    ['Oslo', 1, 'y'],
    ['Rome', 3, 'w'],
    ['Oslo', 1, 'v'],
  ];
  sheet.addRows(rows);
  const result = (keys) => {
    const copy = new Workbook().addWorksheet('S');
    copy.model = sheet.model;
    copy.sortRows('A1:C4', keys);
    return [1, 2, 3, 4].map((row) => copy.getRow(row).values.slice(1));
  };
  const expected = [rows[3], rows[1], rows[2], rows[0]];
  // A column key goes before a letter, as in getColumn. "B" is the third column.
  assert.deepEqual(result(['city', { column: 2, descending: true }, 'B']), expected);
  assert.deepEqual(result(['A', { column: 'units', descending: true }, { column: 'B' }]), expected);
  assert.deepEqual(result('B'), [rows[3], rows[2], rows[0], rows[1]]);
  assert.deepEqual(result([{ column: 'c', descending: null }]), result('B'));
  assert.deepEqual(result([{ column: 'c', descending: 1 }]), result('B').reverse());
});

const unchanged = (sheet, action, error) => {
  const before = sheet.model;
  assert.throws(action, error);
  assert.deepEqual(sheet.model, before);
};

test('a wrong argument is refused before anything changes', () => {
  const sheet = column([3, 1, 2]);
  const columns = sheet.columns.length;
  const fails = (type, pattern, ...args) =>
    unchanged(sheet, () => sheet.sortRows(...args), { name: type, message: pattern });
  for (const range of ['A2:B4:C5', 'S!A2:B4', 'A:B', 'B4:A2', '', 'A0:B2'])
    fails('RangeError', /./, range, 'A');
  for (const range of [undefined, null, 7, {}]) fails('TypeError', /range/, range, 'A');
  for (const key of ['C', 3, 'XFD', { column: 'C' }]) fails('RangeError', /A2:B4/, 'A2:B4', key);
  for (const key of ['missing', '1', 0, 1.5, 16385, '']) fails('RangeError', /./, 'A2:B4', key);
  for (const key of [undefined, null, true, [null], [['A']], {}, { column: ['A'] }])
    fails('TypeError', /sort/, 'A2:B4', key);
  fails('TypeError', /descending/, 'A2:B4', { column: 'A', descending: 'yes' });
  fails('TypeError', /caseSensitive/, 'A2:B4', 'A', { caseSensitive: 'no' });
  fails('RangeError', /64/, 'A2:B4', []);
  fails('RangeError', /64/, 'A2:B4', Array(65).fill('A'));
  assert.equal(sheet.columns.length, columns);
  assert.equal(sheet.sortRows('A2:B4', Array(64).fill('A'), null), undefined);
  assert.deepEqual(down(sheet, 1, 3), [1, 2, 3]);
  assert.equal(sheet.columns.length, columns);
});

test('a key formula needs a cached result and an invalid date is refused', () => {
  const sheet = column([3, { formula: 'C3' }, 2]);
  unchanged(sheet, () => sheet.sortRows('A2:B4', ['B', 'A']), /A2:B4.*A3/);
  // Other columns need no result.
  sheet.sortRows('A2:B4', { column: 'B', descending: true });
  assert.deepEqual(read(sheet, 'A2 A3 A4'), [2, 'C3', 3]);
  const date = new Date(0);
  sheet.getCell('A2').value = date;
  sheet.getCell('A3').value = 1;
  date.setTime(NaN);
  assert.throws(() => sheet.sortRows('A2:B4', 'A'), /A2:B4.*A2/);
  assert.deepEqual(down(sheet, 2, 3), [2, 1, 0]);
});

test('only the cells inside the range move', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  sheet.columns = [{ width: 10 }, { width: 12, font: { bold: true } }, {}, {}];
  sheet.addRows([
    ['Name', 'Units', 'Keep'],
    ['c', { text: 'site', hyperlink: 'https://c.example', tooltip: 'tip' }, 'k2'],
    ['a', 2, 'k3'],
    ['b', null, 'k4'],
  ]);
  sheet.getCell('A2').note = 'about c';
  sheet.getCell('A2').fill = solid('FFFF0000');
  sheet.getCell('B4').numFmt = '0.00';
  sheet.getRow(2).height = 40;
  sheet.getRow(3).outlineLevel = 1;
  sheet.dataValidations.add('A3', { type: 'list', formulae: ['"a,b"'] });
  sheet.addConditionalFormatting({
    ref: 'A2:A4',
    rules: [{ type: 'expression', formulae: ['$A2="a"'], style: { font: { bold: true } } }],
  });
  book.definedNames.add('S!$A$3', 'Pick');
  const image = book.addImage({ buffer: new Uint8Array([1]), extension: 'png' });
  sheet.addImage(image, 'C2:D3');
  const { model } = sheet;
  sheet.sortRows('A2:B4', 'A');
  assert.deepEqual(read(sheet, 'A1 A2 A3 A4 C2 C3 C4'), ['Name', 'a', 'b', 'c', 'k2', 'k3', 'k4']);
  assert.equal(sheet.getCell('B4').hyperlink, 'https://c.example');
  assert.equal(sheet.getCell('B4').value.tooltip, 'tip');
  assert.equal(sheet.getCell('B2').value, 2);
  assert.equal(sheet.getCell('B3').value, null);
  assert.equal(sheet.getCell('B3').numFmt, '0.00');
  assert.equal(sheet.getCell('A4').note, 'about c');
  assert.equal(sheet.getCell('A2').note, undefined);
  assert.deepEqual(sheet.getCell('A4').fill, solid('FFFF0000'));
  assert.equal(sheet.getCell('A2').fill, undefined);
  assert.deepEqual(
    [2, 3, 4].map((row) => [sheet.getRow(row).height, sheet.getRow(row).outlineLevel]),
    [
      [40, 0],
      [undefined, 1],
      [undefined, 0],
    ],
  );
  const after = sheet.model;
  for (const key of ['dataValidations', 'conditionalFormattings', 'media', 'cols', 'merges'])
    assert.deepEqual(after[key], model[key], key);
  assert.deepEqual(book.definedNames.getRanges('Pick').ranges, ['S!$A$3']);
});

test('hidden rows keep their cells, as in Excel', () => {
  const sheet = column([5, 4, null, 3, 2, 1]);
  sheet.getRow(3).hidden = true;
  sheet.getRow(6).hidden = true;
  // A row that does not take part needs no cached result.
  sheet.getCell('A6').value = { formula: 'Z1' };
  sheet.sortRows('A2:B7', 'A');
  assert.deepEqual(down(sheet, 2, 6), [5, 1, 3, 0, 4, 2]);
  assert.deepEqual(
    [2, 3, 4, 5, 6, 7].map((row) => sheet.getRow(row).hidden),
    [false, true, false, false, true, false],
  );
});

test('relative references follow their row and references to a sheet stay', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  book.addWorksheet('My rates');
  const formulas = (row) => [
    `A${row}*$F$1+F${row}`,
    `A${row - 1}+$A${row}+A$2`,
    `SUM(A$2:A${row})`,
    `'My rates'!B${row}*Rates!B${row}:C${row}+A${row}`,
    `S!A${row}*2`,
    `"A${row}"&Sales[@Units]&SUM(A:A)&SUM(${row}:${row})`,
    `Jan:Dec!A${row}+[1]Other!A${row}+Rates!${row}:${row}+Rates!A${row}:INDEX(A${row}:A$9,1)`,
    `#REF!A${row}+LOG10(A${row})+Rates!Rate1+A${row}`,
  ];
  // Excel leaves every reference with a sheet name alone, also to the own sheet.
  const moved = (from, to) => [
    ...formulas(to).slice(0, 3),
    `'My rates'!B${from}*Rates!B${from}:C${from}+A${to}`,
    `S!A${from}*2`,
    `"A${from}"&Sales[@Units]&SUM(A:A)&SUM(${to}:${to})`,
    `Jan:Dec!A${from}+[1]Other!A${from}+Rates!${from}:${from}+Rates!A${from}:INDEX(A${to}:A$9,1)`,
    `#REF!A${from}+LOG10(A${to})+Rates!Rate1+A${to}`,
  ];
  [30, 10, 20].forEach((key, i) => {
    sheet.getCell(i + 2, 1).value = key;
    formulas(i + 2).forEach((formula, j) => {
      sheet.getCell(i + 2, 10 + j).value = { formula, result: key + j };
    });
  });
  sheet.getCell('G1').value = { formula: 'A2', result: 30 };
  sheet.sortRows('A2:Q4', 'A');
  for (const [to, from, key] of [
    [2, 3, 10],
    [3, 4, 20],
    [4, 2, 30],
  ])
    moved(from, to).forEach((formula, j) =>
      assert.deepEqual(sheet.getCell(to, 10 + j).value, { formula, result: key + j }),
    );
  // A formula outside the range keeps its address and its cached result.
  assert.deepEqual(sheet.getCell('G1').value, { formula: 'A2', result: 30 });
});

test('a reference may not leave the grid', () => {
  const sheet = column([2, 3, 1]);
  sheet.getCell('C4').value = { formula: 'B1+#REF!', result: 1 };
  sheet.getCell('C2').value = { formula: '#REF!+B2', result: 1 };
  unchanged(sheet, () => sheet.sortRows('A2:C4', 'A'), /A2:C4.*C4/);
  sheet.getCell('C4').value = null;
  sheet.sortRows('A2:C4', 'A');
  assert.equal(sheet.getCell('C3').formula, '#REF!+B3');
  const long = column([2, 1]);
  long.getCell('C1048576').value = { formula: 'B1048576', result: 1 };
  long.getCell('C2').value = { formula: 'SUM(B2:B1048576)', result: 1 };
  unchanged(long, () => long.sortRows('A2:C3', 'A'), /A2:C3.*C2/);
});

test('every cell of a shared formula keeps the right formula', async () => {
  const filled = (ref) => {
    const sheet = column([3, 1, 2, 5, 4]);
    sheet.fillFormula(ref, `B${ref.slice(1, 2)}+$B$1`, (row, col) => row * 10 + col);
    return sheet;
  };
  const check = async (sheet, expected, range = 'A2:C6') => {
    sheet.sortRows(range, 'A');
    const formulas = () =>
      Object.fromEntries(Object.keys(expected).map((ref) => [ref, sheet.getCell(ref).formula]));
    assert.deepEqual(formulas(), expected);
    sheet = (await reload(sheet.workbook)).worksheets[0];
    assert.deepEqual(formulas(), expected);
    return sheet;
  };
  const all = Object.fromEntries([2, 3, 4, 5, 6].map((row) => [`C${row}`, `B${row}+$B$1`]));
  await check(filled('C2:C6'), all);
  // The master is above the range and stays, or it moves away from members outside.
  await check(filled('C1:C6'), { C1: 'B1+$B$1', ...all });
  await check(filled('C2:C8'), { ...all, C7: 'B7+$B$1', C8: 'B8+$B$1' });
  await check(filled('C2:E6'), { ...all, D2: 'C2+$B$1', E6: 'D6+$B$1', D4: 'C4+$B$1' });
  // Only a part of the group is in the range, without its master.
  const part = await check(filled('C2:C6'), all, 'A4:C6');
  assert.deepEqual(down(part, 2, 5), [0, 1, 2, 4, 3]);
  // A link to a formula without a declared group counts as well.
  const linked = column([2, 1]);
  linked.getCell('C2').value = { formula: 'B2*2', result: 1 };
  linked.getCell('D9').value = { sharedFormula: 'C2', result: 5 };
  linked.sortRows('A2:C3', 'A');
  assert.deepEqual(linked.getCell('D9').value, { formula: 'C9*2', result: 5 });
  assert.equal(linked.getCell('C3').formula, 'B3*2');
  // The cached result goes with its cell.
  const results = filled('C2:C6');
  results.sortRows('A2:C6', 'A');
  assert.deepEqual(
    [2, 3, 4, 5, 6].map((row) => results.getCell(row, 3).result),
    [33, 43, 23, 63, 53],
  );
});

test('cells that cannot move are refused with their address', () => {
  const fails = (prepare, pattern, range = 'A2:C4') => {
    const sheet = column([3, 1, 2]);
    prepare(sheet);
    unchanged(sheet, () => sheet.sortRows(range, 'A'), {
      message: new RegExp(`^Cannot sort ${range}: .*${pattern}`),
    });
  };
  fails((sheet) => sheet.mergeCells('C4:D5'), 'C4:D5');
  fails((sheet) => sheet.mergeCells('C1:C2'), 'C1:C2');
  fails((sheet) => sheet.getCell('C3').merge(sheet.getCell('F9')), 'C3');
  fails((sheet) => sheet.getCell('F9').merge(sheet.getCell('C3')), 'C3');
  fails((sheet) => sheet.getCell('C3').addMergeRef(), 'C3');
  const array = (address, ref, dynamic) => (sheet) => {
    sheet.getCell(address).value = {
      formula: 'A2:A4*2',
      shareType: 'array',
      ref,
      dynamic,
      result: 1,
    };
  };
  fails(array('C2', 'C2:C4', false), 'C2:C4');
  fails(array('C3', 'C3', false), 'C3');
  fails(array('C1', 'C1:C2', true), 'C1:C2');
  // Arrays and merges beside the range do not matter.
  const sheet = column([3, 1, 2]);
  sheet.mergeCells('A1:C1');
  array('D2', 'D2:D4', false)(sheet);
  sheet.sortRows('A2:C4', 'A');
  assert.deepEqual(down(sheet, 1, 3), [1, 2, 3]);
});

test('a row edit or a formula fill in progress refuses a sort', () => {
  const sheet = column([3, 1, 2]);
  sheet.columns = [{ key: 'key' }];
  const input = {
    get key() {
      sheet.sortRows('A2:B4', 'A');
      return 1;
    },
  };
  assert.throws(() => sheet.insertRow(2, input), /Cannot sort A2:B4/);
  assert.throws(
    () => sheet.fillFormula('C2:C4', 'A2', () => sheet.sortRows('A2:B4', 'A')),
    /Cannot sort A2:B4/,
  );
  assert.deepEqual(down(sheet, 1, 3), [3, 1, 2]);
});

const tabled = (options = {}) => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'B2',
    totalsRow: true,
    columns: [{ name: 'Item' }, { name: 'Units', totalsRowFunction: 'sum' }, { name: 'Double' }],
    rows: [
      ['c', 3, { formula: 'C3*2', result: 6 }],
      ['a', 1, { formula: 'C4*2', result: 2 }],
      ['b', 2, { formula: 'Sales[@Units]*2', result: 4 }],
    ],
    ...options,
  });
  return { book, sheet, table };
};
const items = (sheet, count, top = 3) => down(sheet, 2, count, top);

test('the rows of a table keep their new order after later edits', async () => {
  const { book, sheet, table } = tabled();
  sheet.sortRows('B3:D5', 'C');
  assert.deepEqual(items(sheet, 4), ['a', 'b', 'c', 'Total']);
  const formulas = ['C3*2', 'Sales[@Units]*2', 'C5*2'];
  assert.deepEqual(read(sheet, 'D3 D4 D5'), formulas);
  assert.deepEqual(
    table.rows.map((row) => row[0]),
    ['a', 'b', 'c'],
  );
  assert.deepEqual(
    sheet.model.tables[0].rows.map((row) => row[2].formula),
    formulas,
  );
  table.commit();
  table.addRow(['0', 9, { formula: 'C6*2', result: 18 }]);
  table.commit();
  assert.deepEqual(items(sheet, 5), ['a', 'b', 'c', '0', 'Total']);
  assert.deepEqual(read(sheet, 'D3 D4 D5 D6'), [...formulas, 'C6*2']);
  const copy = await reload(book);
  const loaded = copy.worksheets[0];
  loaded.sortRows('B3:D6', { column: 'C', descending: true });
  loaded.getTable('Sales').removeRows(3);
  loaded.getTable('Sales').commit();
  assert.deepEqual(items(loaded, 4), ['0', 'c', 'b', 'Total']);
  assert.deepEqual(read(loaded, 'D3 D4 D5'), ['C3*2', 'C4*2', 'Sales[@Units]*2']);
});

test('sorting part of the rows and rows with gaps keeps table and grid together', () => {
  const { sheet, table } = tabled({
    rows: [['d', 4], [], ['b', 2], [], ['a', , 'x'], ['c', 3]],
  });
  sheet.getCell('C7').value = 1;
  sheet.sortRows('B4:D8', 'B');
  assert.deepEqual(items(sheet, 6), ['d', 'a', 'b', 'c', null, null]);
  assert.deepEqual(
    table.rows.map((row) => [row.length, row[0], 1 in row]),
    [
      [2, 'd', true],
      [3, 'a', false],
      [2, 'b', true],
      [2, 'c', true],
      [0, undefined, false],
      [0, undefined, false],
    ],
  );
  table.addRow(['e', 5]);
  table.commit();
  assert.deepEqual(items(sheet, 8), ['d', 'a', 'b', 'c', null, null, 'e', 'Total']);
  assert.equal(sheet.getCell('C4').value, 1);
});

test('a range beside, below or around a table follows its shape', () => {
  const { sheet, table } = tabled();
  sheet.getCell('F3').value = 'with c';
  sheet.getCell('F4').value = 'with a';
  // Other columns can move along. The table must take part with whole data rows.
  sheet.sortRows('A3:F5', 'B');
  assert.deepEqual(read(sheet, 'F3 F4 F5'), ['with a', null, 'with c']);
  for (const range of ['B2:D5', 'B3:D6', 'B3:C5', 'C3:D5', 'B1:D5', 'B3:D9', 'A4:B4', 'B2:D2'])
    unchanged(sheet, () => sheet.sortRows(range, range === 'A4:B4' ? 'B' : 'C'), {
      message: new RegExp(`^Cannot sort ${range}: .*Sales.*B3:D5`),
    });
  sheet.getCell('B8').value = 2;
  sheet.getCell('B9').value = 1;
  sheet.sortRows('B7:D9', 'B');
  assert.deepEqual(items(sheet, 3, 7), [1, 2, null]);
  table.addRow(['0', 0, null]);
  const { rows } = table;
  unchanged(sheet, () => sheet.sortRows('B3:D5', 'B'), /pending.*Sales|Sales.*pending/i);
  assert.equal(table.rows, rows);
  table.commit();
  sheet.sortRows('B3:D6', 'B');
  assert.deepEqual(items(sheet, 4), ['0', 'a', 'b', 'c']);
});

test('a table without rows and a table with shared formulas can be sorted', async () => {
  const empty = tabled({ rows: [] });
  empty.sheet.sortRows('B3:D3', 'B');
  empty.table.addRow(['x', 1]);
  empty.table.commit();
  assert.equal(empty.sheet.getCell('B3').value, 'x');

  const { book } = tabled({ totalsRow: false });
  book.worksheets[0].fillFormula('D3:D5', 'C3*3', [9, 3, 6]);
  const sheet = (await reload(book)).worksheets[0];
  const table = sheet.getTable('Sales');
  assert.equal(table.rows[1][2].sharedFormula, 'D3');
  sheet.sortRows('B3:D5', 'B');
  table.addRow(['d', 4]);
  table.commit();
  assert.deepEqual(read(sheet, 'D3 D4 D5'), ['C3*3', 'C4*3', 'C5*3']);
  assert.deepEqual(
    [3, 4, 5].map((row) => sheet.getCell(row, 4).result),
    [3, 6, 9],
  );
});

test('stored table rows with an old formula group can be sorted', async () => {
  const { book } = tabled({ totalsRow: false });
  book.worksheets[0].fillFormula('D3:D5', 'C3*3', [9, 3, 6]);
  const loaded = await book.xlsx.writeBuffer();
  for (const [range, formulas] of [
    ['B3:D5', ['C3*3', 'C4*3', 'C5*3']],
    ['B3:D4', ['C3*3', 'C4*3', 'C5*3']],
  ]) {
    const sheet = (await new Workbook().xlsx.load(loaded)).worksheets[0];
    for (const address of ['D3', 'D4', 'D5']) sheet.getCell(address).value = 1;
    sheet.sortRows(range, 'B');
    assert.deepEqual(read(sheet, 'D3 D4 D5'), [1, 1, 1]);
    // Without the sort a commit would write the stored formulas as well.
    const table = sheet.getTable('Sales');
    table.addRow(['d', 4]);
    table.commit();
    const { worksheets } = await reload(sheet.workbook);
    assert.deepEqual(read(worksheets[0], 'D3 D4 D5'), formulas);
  }
});

test('one array for several table rows does not mix up their formulas', () => {
  const row = ['x', 1, { formula: 'C3+1', result: 2 }];
  const { sheet, table } = tabled({ rows: [['z', 5], row, ['a', 1], row] });
  sheet.sortRows('B3:D6', 'B');
  assert.deepEqual(read(sheet, 'B3 D4 D5 B6'), ['a', 'C3+1', 'C2+1', 'z']);
  assert.deepEqual(
    table.rows.map((cells) => cells[2]?.formula),
    [undefined, 'C3+1', 'C2+1', undefined],
  );
  // Nothing is pending, so another sort works.
  sheet.sortRows('B3:D6', { column: 'B', descending: true });
  assert.deepEqual(items(sheet, 4), ['z', 'x', 'x', 'a']);
});

test('changing one cell after a sort leaves the others alone', async () => {
  const source = new Workbook();
  const first = source.addWorksheet('S');
  first.getColumn(2).font = { name: 'Arial', size: 9 };
  for (let row = 1; row <= 6; row++)
    first.addRow([7 - row, 'x']).getCell(1).fill = solid(row % 2 ? 'FFFF0000' : 'FF00FF00');
  const sheet = (await reload(source)).worksheets[0];
  const view = sheet.getCell('B6').font;
  sheet.sortRows('A1:B6', 'A');
  const fills = () => [1, 2, 3, 4, 5, 6].map((row) => sheet.getCell(row, 1).fill.fgColor.argb);
  const before = fills();
  assert.deepEqual(before, [
    'FF00FF00',
    'FFFF0000',
    'FF00FF00',
    'FFFF0000',
    'FF00FF00',
    'FFFF0000',
  ]);
  sheet.getCell('A3').fill = solid('FF0000FF');
  assert.deepEqual(fills(), before.with(2, 'FF0000FF'));
  sheet.getCell('B2').font = { name: 'Arial', size: 20 };
  const sizes = [1, 2, 3, 4, 5, 6].map((row) => sheet.getCell(row, 2).font.size);
  assert.deepEqual(sizes, [9, 20, 9, 9, 9, 9]);
  assert.equal(view.size, 9);
  assert.equal(sheet.getColumn(2).font.size, 9);
});

test('a cell handle stays at its address and shows what moved there', () => {
  const sheet = column([2, 1, null]);
  const { font } = Object.assign(sheet.getCell('A2'), { font: { bold: true } });
  const [top, next, blank] = ['A2', 'A3', 'A4'].map((ref) => sheet.getCell(ref));
  sheet.sortRows('A2:B4', 'A');
  assert.deepEqual([top.value, next.value, blank.value], [1, 2, null]);
  assert.equal(sheet.getCell('A2'), top);
  // An open style belongs to the content.
  font.italic = true;
  assert.equal(next.font.italic, true);
  assert.equal(top.font, undefined);
  top.value = 5;
  assert.equal(sheet.getCell('A2').value, 5);
});

test('a position that empties looks like a cell that was never used', () => {
  const sheet = new Workbook().addWorksheet('S');
  sheet.getColumn(1).numFmt = '0.0';
  sheet.getCell('A9').value = 1;
  Object.assign(sheet.getCell('A9'), { numFmt: '0%', note: 'n' });
  const handle = sheet.getCell('A9');
  sheet.sortRows('A1:A9', 'A');
  assert.deepEqual([handle.value, handle.note, handle.numFmt], [null, undefined, '0.0']);
  assert.deepEqual([sheet.getCell('A1').numFmt, sheet.getCell('A1').note], ['0%', 'n']);
  handle.numFmt = '0.00';
  assert.equal(sheet.getColumn(1).numFmt, '0.0');
});

test('a tall sparse range allocates only the rows it fills', () => {
  const sheet = new Workbook().addWorksheet('S');
  const cells = [
    [1000000, 'c', 1],
    [500, 'a', 2],
    [40, null, 3],
    [70000, null, 4],
    [70001, 'b', 5],
  ];
  for (const [row, key, value] of cells) {
    if (key) sheet.getCell(row, 1).value = key;
    sheet.getCell(row, 2).value = value;
  }
  const start = performance.now();
  sheet.sortRows('A2:B1048576', 'A');
  assert.ok(performance.now() - start < 500);
  assert.deepEqual(down(sheet, 1, 3), ['a', 'b', 'c']);
  // Rows with blank keys come after them and keep their distance.
  assert.equal(sheet.findCell('B43').value, 3);
  assert.equal(sheet.findCell('B70002').value, 4);
  let rows = 0;
  sheet.eachRow(() => rows++);
  assert.equal(rows, 5);
});

test('model copies and saved files hold the sorted rows', async () => {
  const sheet = column([3, new Date('2024-05-06'), 'x', null, 1]);
  sheet.getCell('C2').value = { formula: 'A2*2', result: 6 };
  sheet.sortRows('A2:C6', 'A');
  const expected = [1, 3, new Date('2024-05-06'), 'x', null];
  const copy = new Workbook();
  copy.model = sheet.workbook.model;
  const other = new Workbook().addWorksheet('T');
  other.model = sheet.model;
  for (const target of [sheet, copy.worksheets[0], other, (await reload(copy)).worksheets[0]]) {
    assert.deepEqual(down(target, 1, 5), expected);
    assert.equal(target.getCell('C3').formula, 'A3*2');
  }
});

test('pending rows of a streaming sheet can be sorted', async () => {
  const output = new PassThrough();
  const done = buffer(output);
  const book = new stream.xlsx.WorkbookWriter({ stream: output, useStyles: true });
  const sheet = book.addWorksheet('S');
  sheet.addRow(['Key', 'Double']).commit();
  sheet.fillFormula('B2:B6', 'A2*2', [6, 2, 4, 18, 16]);
  [3, 1, 2, 9, 8].forEach((key, i) => (sheet.getCell(i + 2, 1).value = key));
  sheet.getCell('A2').font = { bold: true };
  assert.throws(() => sheet.sortRows('A1:B6', 'A'), /^Error: Cannot sort A1:B6: .*row 1/);
  sheet.sortRows('A2:B4', 'A');
  sheet.getRow(5).commit();
  assert.throws(() => sheet.sortRows('A5:B6', 'A'), /Cannot sort A5:B6: .*row 5/);
  sheet.commit();
  assert.throws(() => sheet.sortRows('A7:B8', 'A'), /committed/);
  await book.commit();
  const loaded = (await new Workbook().xlsx.load(await done)).worksheets[0];
  assert.deepEqual(down(loaded, 1, 5), [1, 2, 3, 9, 8]);
  assert.deepEqual(read(loaded, 'B2 B3 B4 B5 B6'), ['A2*2', 'A3*2', 'A4*2', 'A5*2', 'A6*2']);
  assert.deepEqual(
    [2, 3, 4, 5, 6].map((row) => loaded.getCell(row, 2).result),
    [2, 4, 6, 18, 16],
  );
  assert.equal(loaded.getCell('A4').font.bold, true);
});

test('committed formulas of a streaming sheet still count', async () => {
  const output = new PassThrough();
  const done = buffer(output);
  const book = new stream.xlsx.WorkbookWriter({ stream: output });
  const sheet = book.addWorksheet('S');
  sheet.getCell('A1').value = { formula: 'B1*2', shareType: 'shared', ref: 'A1:A3', result: 2 };
  sheet.getCell('C1').value = { formula: 'B1:B4', shareType: 'array', ref: 'C1:C4', result: 1 };
  sheet.getRow(1).commit();
  sheet.getCell('A2').value = { sharedFormula: 'A1', result: 6 };
  sheet.getCell('A3').value = { sharedFormula: 'A1', result: 4 };
  assert.throws(() => sheet.sortRows('A2:C3', 'A'), /Cannot sort A2:C3: .*C1:C4/);
  sheet.sortRows('A2:B3', 'A');
  await book.commit();
  const loaded = (await new Workbook().xlsx.load(await done)).worksheets[0];
  assert.deepEqual(read(loaded, 'A1 A2 A3'), ['B1*2', 'B2*2', 'B3*2']);
  assert.deepEqual([loaded.getCell('A2').result, loaded.getCell('A3').result], [4, 6]);
});

// A small generator, so that a failure can be repeated.
const random = (seed) => () => {
  seed = (seed + 0x6d2b79f5) | 0;
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
  t ^= t + Math.imul(t ^ (t >>> 7), 61 | t);
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
};

test('random sorts agree with a plain list of rows', async () => {
  const kinds = ['', 'a', 'A', 'b', 'a-b', 'ab', 'c'];
  const place = (value) =>
    typeof value === 'number'
      ? 0
      : typeof value === 'string'
        ? 1
        : typeof value === 'boolean'
          ? 2
          : 3;
  const compare = (a, b) => {
    if (place(a) !== place(b)) return place(a) - place(b);
    if (typeof a === 'string') {
      const [x, y] = [a, b].map(
        (s) => s.toLowerCase().replace('-', '') + (s.includes('-') ? '-' : ''),
      );
      return x < y ? -1 : Number(x > y);
    }
    return typeof a === 'object' ? 0 : a - b;
  };
  for (let seed = 1; seed <= 120; seed++) {
    const next = random(seed);
    const pick = (list) => list[Math.floor(next() * list.length)];
    const book = new Workbook();
    const sheet = book.addWorksheet('S');
    book.addWorksheet('T');
    const top = 3 + Math.floor(next() * 4);
    const count = 2 + Math.floor(next() * 14);
    const bottom = top + count - 1;
    const last = bottom + 3;
    const shared = [top - Math.floor(next() * 3), last - Math.floor(next() * 5)];
    const rows = [];
    const value = () =>
      pick([null, null, 1, 2, 3, -1.5, true, false, { error: '#N/A' }, pick(kinds), pick(kinds)]);
    // What a formula refers to: rows from its own one, fixed rows and another sheet.
    const formula = ({ near, far, fixed, other }, row) =>
      `A${row}+B${row + near}*$C$${fixed}+SUM(A$1:B${row + far})+T!B${other}`;
    for (let row = 1; row <= last; row++) {
      const record = {
        a: value(),
        b: value(),
        style: next() < 0.6 ? 'FF' + String(row * 1000 + seed).padStart(6, '0') : undefined,
        formula: next() < 0.6 && {
          near: Math.floor(next() * 5) - 2,
          far: Math.floor(next() * 4),
          fixed: 1 + Math.floor(next() * 9),
          other: row,
        },
        hidden: next() < 0.1,
        shared: row >= shared[0] && row <= shared[1],
        beside: row * 7,
      };
      if (row < 3 && record.formula) record.formula.near = 0;
      if (record.formula && row >= top && row <= bottom && top + record.formula.near < 1)
        record.formula.near = 0;
      rows[row] = record;
      if (record.a !== null) sheet.getCell(row, 1).value = record.a;
      if (record.b !== null) sheet.getCell(row, 2).value = record.b;
      if (record.style) sheet.getCell(row, 4).fill = solid(record.style);
      if (record.formula)
        sheet.getCell(row, 5).value = { formula: formula(record.formula, row), result: row };
      sheet.getCell(row, 7).value = record.beside;
      if (record.hidden) sheet.getRow(row).hidden = true;
    }
    sheet.fillFormula(`F${shared[0]}:F${shared[1]}`, `G${shared[0]}-$A$2`, (row) => row);
    const subject = seed % 5 ? sheet : (await reload(book)).worksheets[0];

    const keys = pick([['a'], ['b'], ['a', 'b'], ['b', 'a']]).map((name) => [name, next() < 0.5]);
    const visible = rows
      .map((_, row) => row)
      .filter((row) => row >= top && row <= bottom && !rows[row].hidden);
    const moved = [...visible].sort((x, y) => {
      for (const [name, descending] of keys) {
        const [p, q] = [rows[x][name], rows[y][name]];
        if (p === null || q === null) {
          if (p !== q) return p === null ? 1 : -1;
          continue;
        }
        const order = compare(p, q);
        if (order) return descending ? -order : order;
      }
      return x - y;
    });
    subject.sortRows(
      `A${top}:F${bottom}`,
      keys.map(([name, descending]) => ({ column: name.toUpperCase(), descending })),
    );
    const source = rows.map((_, row) => row);
    visible.forEach((row, i) => (source[row] = moved[i]));
    for (let row = 1; row <= last; row++) {
      const from = rows[source[row]];
      const expected = {
        a: from.a,
        b: from.b,
        style: from.style,
        formula: from.formula ? formula(from.formula, row) : undefined,
        result: from.formula ? source[row] : undefined,
        shared: from.shared ? `G${row}-$A$2` : undefined,
        sharedResult: from.shared ? source[row] : undefined,
        beside: rows[row].beside,
        hidden: rows[row].hidden,
      };
      const cell = (col) => subject.getCell(row, col);
      const actual = {
        a: cell(1).value,
        b: cell(2).value,
        style: cell(4).fill?.fgColor.argb,
        formula: cell(5).formula,
        result: cell(5).result,
        shared: cell(6).formula,
        sharedResult: cell(6).result,
        beside: cell(7).value,
        hidden: subject.getRow(row).hidden,
      };
      assert.deepEqual(actual, expected, `seed ${seed}, row ${row}`);
    }
    if (seed % 20 === 0) await book.xlsx.writeBuffer();
  }
});
