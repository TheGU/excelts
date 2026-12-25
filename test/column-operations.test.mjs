import { storedRow } from './sparse-handles.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

test('header arrays, sparse values and iteration use one-based coordinates', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: 'label', header: ['Top', 'Bottom'] }, { key: 'num' }];
  const col = sheet.getColumn('label');
  assert.equal(col.headerCount, 2);
  assert.deepEqual(col.headers, ['Top', 'Bottom']);
  col.values = [1, , 2, null, 3];
  assert.deepEqual(col.values, [, 1, 'Bottom', 2, , 3]);
  col.values = [, 1, 2];
  assert.deepEqual(col.values, [, 1, 2, 2, , 3]);
  sheet.getCell('B6').value = 7;
  const seen = [];
  col.eachCell((cell, i) => seen.push([cell.address, i]));
  assert.deepEqual(seen, [
    ['A1', 1],
    ['A2', 2],
    ['A3', 3],
    ['A5', 5],
    ['A6', 6],
  ]);
  const all = [];
  col.eachCell({ includeEmpty: true }, (_, n) => all.push(n));
  assert.deepEqual(all, [1, 2, 3, 4, 5, 6]);
  col.header = 'Changed';
  assert.equal(sheet.getCell('A1').value, 'Changed');
  assert.throws(() => {
    col.values = [4, Infinity];
  });
  assert.equal(sheet.getCell('A1').value, 'Changed');
});

test('key changes are atomic and visible to existing rows', () => {
  const s = new Workbook().addWorksheet();
  s.columns = [{ key: 'before' }, { key: 'other' }];
  const row = s.addRow(['ok']);
  const c = s.getColumn(1);
  c.key = 'after';
  assert.equal(s.getColumnKey('before'), undefined);
  assert.equal(row.getCell('after').text, 'ok');
  assert.throws(() => {
    c.key = 'other';
  });
  assert.equal(c.key, 'after');
  s.setColumnKey('alias', c);
  assert.equal(s.getColumn('alias'), c);
  s.deleteColumnKey('alias');
  const entries = [];
  s.eachColumnKey((col, key) => entries.push([key, col.number]));
  assert.deepEqual(entries, [
    ['other', 2],
    ['after', 1],
  ]);
  s.columns = [{ key: 'new' }];
  assert.throws(() => {
    c.key = 'stale';
  });
  assert.equal(s.getColumnKey('stale'), undefined);
});

test('visibility, outlines, row dimensions and inherited styles round trip', async () => {
  const w = new Workbook();
  const s = w.addWorksheet('Grid', {
    properties: {
      outlineLevelRow: 2,
      outlineLevelCol: 1,
      defaultRowHeight: 18,
      defaultColWidth: 14,
    },
  });
  s.columns = [{ width: 21, style: { font: { bold: true } }, hidden: true, outlineLevel: 1 }, {}];
  const col = s.getColumn(1);
  const row = s.getRow(4);
  row.numFmt = '0.00%';
  row.outlineLevel = 1;
  row.hidden = true;
  s.getRow(7).hidden = true;
  s.getColumn(4).hidden = true;
  row.getCell(1).value = 0.5;
  row.getCell(2).value = 0;
  assert.deepEqual(row.dimensions, { min: 1, max: 2 });
  assert.equal(row.getCell(1).font.bold, true);
  assert.equal(row.getCell(1).numFmt, '0.00%');
  assert.equal(col.collapsed, true);
  assert.equal(row.collapsed, false);
  assert.throws(() => {
    row.outlineLevel = 8;
  });
  const copy = (await new Workbook().xlsx.load(await w.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getColumn(1).hidden, true);
  assert.equal(copy.getColumn(4).hidden, true);
  assert.equal(copy.getColumn(1).outlineLevel, 1);
  assert.equal(copy.getRow(4).hidden, true);
  assert.equal(copy.getRow(7).hidden, true);
  assert.equal(copy.getRow(4).outlineLevel, 1);
  assert.equal(copy.properties.outlineLevelRow, 2);
  assert.equal(copy.properties.defaultRowHeight, 18);
  assert.equal(copy.properties.defaultColWidth, 14);
  assert.equal(copy.getCell('A10').font.bold, true);
  assert.equal(copy.getCell('C4').numFmt, '0.00%');
});

test('new cells combine row and column styles and property edits propagate independently', () => {
  const s = new Workbook().addWorksheet();
  const col = s.getColumn(2),
    row = s.getRow(1);
  col.font = { bold: true };
  col.numFmt = '0.00';
  row.font = { italic: true };
  row.values = ['A', 2];
  const b = row.getCell(2);
  assert.equal(b.font.italic, true);
  assert.equal(b.numFmt, '0.00');
  col.numFmt = '0.00%';
  assert.equal(b.numFmt, '0.00%');
  assert.equal(row.getCell(1).numFmt, undefined);
  assert.equal(s.getCell('B2').font.bold, true);
  assert.equal(s.getCell('B2').font.italic, undefined);
});

test('worksheet property snapshots validate again at export', async () => {
  const book = new Workbook();
  assert.throws(() => book.addWorksheet('Invalid', { properties: { outlineLevelRow: 8 } }));
  assert.equal(book.worksheets.length, 0);
  const sheet = book.addWorksheet('Grid', {
    properties: {
      tabColor: { argb: 'FF115533' },
      outlineProperties: { summaryBelow: false, summaryRight: true },
      showGridLines: false,
    },
  });
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.deepEqual(copy.properties, sheet.properties);
  sheet.properties.defaultRowHeight = -4;
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
});

test('undefined resets row and column outline levels without accepting invalid numbers', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A1').value = 'outlined';
  for (const axis of [sheet.getRow(1), sheet.getColumn(1)]) {
    axis.outlineLevel = 4;
    assert.equal(axis.collapsed, true);
    axis.outlineLevel = undefined;
    assert.equal(axis.outlineLevel, 0);
    assert.equal(axis.collapsed, false);
    for (const invalid of [null, -1, 1.5, 8, NaN])
      assert.throws(() => {
        axis.outlineLevel = invalid;
      }, RangeError);
    assert.equal(axis.outlineLevel, 0);
  }
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getRow(1).outlineLevel, 0);
  assert.equal(copy.getColumn(1).outlineLevel, 0);
});

test('partial outline settings use spreadsheet defaults and validation leaves the caller unchanged', async () => {
  for (const settings of [{ summaryRight: false }, { summaryBelow: false }, {}]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Grid');
    const before = { ...settings };
    sheet.properties.outlineProperties = settings;
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.deepEqual(copy.properties.outlineProperties, {
      summaryBelow: true,
      summaryRight: true,
      ...before,
    });
    assert.deepEqual(settings, before);
  }
});

test('invalid outline flags fail before creating a sheet or writing invalid XML', async () => {
  const book = new Workbook();
  const source = { summaryBelow: false, summaryRight: true };
  const sheet = book.addWorksheet('Valid', { properties: { outlineProperties: source } });
  source.summaryRight = false;
  assert.equal(sheet.properties.outlineProperties.summaryRight, false);
  for (const bad of [null, false, [], { summaryRight: 'false' }, { summaryBelow: 2 }]) {
    assert.throws(
      () => book.addWorksheet('Invalid', { properties: { outlineProperties: bad } }),
      TypeError,
    );
    assert.equal(book.worksheets.length, 1);
    sheet.properties.outlineProperties = bad;
    await assert.rejects(book.xlsx.writeBuffer(), TypeError);
  }
  sheet.properties.outlineProperties = source;
  assert.ok((await book.xlsx.writeBuffer()).length);
});

test('column keys follow object key order without looking up inherited properties', () => {
  const sheet = new Workbook().addWorksheet();
  const order = [
    'zz',
    '4294967295',
    '10',
    '02',
    '0',
    '2',
    '4294967294',
    '__proto__',
    'constructor',
    'toString',
  ];
  sheet.columns = order.map((key) => ({ key }));
  const seen = [];
  sheet.eachColumnKey((column, key) => seen.push([key, column.number]));
  assert.deepEqual(
    seen.map(([k]) => k),
    [
      '0',
      '2',
      '10',
      '4294967294',
      'zz',
      '4294967295',
      '02',
      '__proto__',
      'constructor',
      'toString',
    ],
  );
  const row = sheet.addRow({ ['__proto__']: 'safe' });
  assert.equal(row.getCell(8).value, 'safe');
  assert.equal(row.getCell(9).value, null);
  assert.equal(row.getCell(10).value, null);
});

test('key walks snapshot names, resolve live aliases, and isolate nested walks', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: 'first' }, { key: 'second' }, { key: 'third' }];
  const outer = [],
    inner = [];
  sheet.eachColumnKey((column, key) => {
    outer.push([key, column?.number]);
    if (key === 'first') {
      sheet.deleteColumnKey('second');
      sheet.setColumnKey('second', sheet.getColumn(1));
      sheet.deleteColumnKey('third');
      sheet.setColumnKey('new', sheet.getColumn(3));
      sheet.eachColumnKey((c, k) => inner.push([k, c?.number]));
    }
  });
  assert.deepEqual(outer, [
    ['first', 1],
    ['second', 1],
    ['third', undefined],
  ]);
  assert.deepEqual(inner, [
    ['first', 1],
    ['second', 1],
    ['new', 3],
  ]);
  sheet.spliceColumns(1, 1);
  const after = [];
  sheet.eachColumnKey((c, k) => after.push([k, c.number]));
  // Moved declarations restore their bindings. The independent alias stays on C.
  assert.deepEqual(after, [
    ['second', 1],
    ['new', 3],
    ['third', 2],
  ]);
  sheet.columns = [{ key: 'only' }];
  sheet.eachColumnKey((c, k) => assert.equal(k, 'only'));
});

test('shifting columns moves declarations and styles while handles and aliases keep their coordinates', async () => {
  for (const [remove, insert] of [
    [0, 1],
    [1, 0],
    [1, 2],
    [2, 1],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Keys');
    const style = { numFmt: '0.00', font: { bold: true } };
    sheet.columns = [
      { key: 'first' },
      { key: 'second', hidden: true, width: 13 },
      { key: 'third', header: 'Initial', width: 14, outlineLevel: 2, style },
    ];
    sheet.getCell('C1').value = 'Edited';
    const handles = sheet.columns;
    sheet.setColumnKey('alias', handles[1]);
    sheet.setColumnKey('tailAlias', handles[2]);
    sheet.spliceColumns(2, remove, ...Array.from({ length: insert }, () => ['new']));
    handles.forEach((column, index) => assert.equal(sheet.getColumn(index + 1), column));
    assert.equal(sheet.getColumnKey('alias'), handles[1]);
    assert.equal(sheet.getColumnKey('tailAlias'), handles[2]);
    if (insert) assert.equal(handles[1].hidden, true);
    if (remove < 2) {
      const destination = 3 + insert - remove;
      const third = sheet.getColumn(destination);
      assert.equal(sheet.getColumn('third'), third);
      assert.equal(third.header, 'Initial');
      assert.equal(sheet.getCell(1, destination).value, 'Edited');
      assert.equal(third.width, 14);
      assert.equal(third.outlineLevel, 2);
      assert.equal(third.style, style);
      style.font.italic = true;
      assert.equal(third.font.italic, true);
    } else assert.equal(sheet.getColumnKey('third'), undefined);
    const input = { first: 'a', second: 'b', third: 'c', alias: 'at B', tailAlias: 'at C' };
    const expected = insert > remove ? ['a', 'at B', 'at C', 'c'] : ['a', 'at B', 'at C'];
    assert.deepEqual(sheet.addRow(input).values.slice(1), expected);
    sheet.model = sheet.model;
    assert.deepEqual(sheet.addRow(input).values.slice(1), expected);
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.deepEqual(copy.getRow(3).values.slice(1), expected);
  }
});

test('a failed shift preserves the current handles, definitions and key order', () => {
  const sheet = new Workbook().addWorksheet('Keys');
  sheet.columns = [{ key: 'first' }, { key: 'next', width: 19, hidden: true }];
  const held = sheet.getColumn(2);
  sheet.setColumnKey('alias', held);
  const order = bindings(sheet);
  const style = held.style;
  assert.throws(() => sheet.spliceColumns(1, 0, ['ok', NaN]), TypeError);
  assert.equal(sheet.getColumn(2), held);
  assert.equal(held.key, 'next');
  assert.equal(held.style, style);
  assert.equal(held.width, 19);
  assert.equal(held.hidden, true);
  assert.deepEqual(bindings(sheet), order);
});

test('keyed row assignments honor alias order and additions apply on the next row', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: 'label' }, { key: 'next' }];
  sheet.setColumnKey('2', sheet.getColumn(1));
  assert.equal(sheet.addRow({ label: 'name', 2: 'two' }).getCell(1).value, 'name');
  const input = {
    get label() {
      sheet.setColumnKey('extra', sheet.getColumn(2));
      return 'one';
    },
    next: 'two',
    extra: 'three',
  };
  assert.equal(sheet.addRow(input).getCell(2).value, 'two');
  assert.equal(sheet.addRow(input).getCell(2).value, 'three');
});

test('reassigning the declared key moves it after aliases and survives model copies', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Keys');
  const code = sheet.getColumn(1);
  code.key = 'code';
  sheet.setColumnKey('alias', code);
  sheet.getColumn(2).key = 'other';
  const input = { code: 'original', alias: 'alias', other: 2 };
  assert.equal(sheet.addRow(input).getCell(1).value, 'alias');
  sheet.setColumnKey('code', code);
  assert.equal(sheet.addRow(input).getCell(1).value, 'alias');

  const visited = [];
  sheet.eachColumnKey((column, key) => {
    visited.push(key);
    if (key === 'code') {
      column.key = key;
      assert.deepEqual(bindings(sheet), [
        ['alias', 1],
        ['other', 2],
        ['code', 1],
      ]);
    }
  });
  assert.deepEqual(visited, ['code', 'alias', 'other']);
  assert.equal(sheet.addRow(input).getCell(1).value, 'original');
  sheet.deleteColumnKey('alias');
  sheet.setColumnKey('alias', code);
  code.defn = code.defn;
  const expected = [
    ['other', 2],
    ['alias', 1],
    ['code', 1],
  ];
  assert.deepEqual(bindings(sheet), expected);
  assert.deepEqual(sheet.model.columnKeys, expected);
  book.model = book.model;
  const copy = book.getWorksheet('Keys');
  assert.deepEqual(bindings(copy), expected);
  assert.equal(copy.addRow(input).getCell(1).value, 'original');
});

test('key reassignment preserves numeric ordering and cannot displace an active owner', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: '2' }, { key: 'other' }];
  const first = sheet.getColumn(1);
  const other = sheet.getColumn(2);
  sheet.setColumnKey('10', first);
  sheet.setColumnKey('last', first);
  const before = bindings(sheet);
  first.key = '2';
  assert.deepEqual(bindings(sheet), before);
  assert.equal(sheet.addRow({ 2: 'two', 10: 'ten', last: 'last' }).getCell(1).value, 'last');
  assert.throws(() => {
    first.key = 'other';
  }, /Duplicate/);
  assert.deepEqual(bindings(sheet), before);
  sheet.setColumnKey('2', other);
  assert.throws(() => {
    first.key = '2';
  }, /Duplicate/);
  first.key = 'renamed';
  assert.equal(sheet.getColumnKey('2'), other);
  assert.equal(sheet.getColumnKey('renamed'), first);
});

test('explicit aliases can be rebound without moving the key or allowing foreign columns', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Aliases');
  sheet.columns = [{ key: 'first' }, { key: 'second' }];
  sheet.setColumnKey('title', sheet.getColumn(1));
  sheet.setColumnKey('after', sheet.getColumn(1));
  const before = sheet.addRow({ title: 'original' });
  sheet.setColumnKey('title', sheet.getColumn(2));
  assert.equal(before.getCell(1).value, 'original');
  assert.equal(sheet.addRow({ title: 'updated' }).getCell(2).value, 'updated');
  const names = [];
  sheet.eachColumnKey((_, key) => names.push(key));
  assert.deepEqual(names, ['first', 'second', 'title', 'after']);
  const other = book.addWorksheet('Other');
  assert.throws(() => sheet.setColumnKey('title', other.getColumn(1)), RangeError);
  assert.equal(sheet.getColumnKey('title'), sheet.getColumn(2));
});

test('a deleted key with a pending value cannot partially replace an existing row', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: 'first' }, { key: 'second' }];
  const row = sheet.addRow(['a', 'b']);
  assert.throws(() => {
    row.values = {
      get first() {
        sheet.deleteColumnKey('second');
        return 'c';
      },
      second: 'd',
    };
  }, RangeError);
  assert.deepEqual(row.values.slice(1), ['a', 'b']);
});

test('explicit undefined clears a column value while gaps leave existing cells alone', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Input');
  const column = sheet.getColumn(1);
  column.values = ['old', 'keep', 'change'];
  const first = sheet.getCell('A1');
  first.font = { bold: true };
  first.note = 'Keep note';
  column.values = [undefined, , 'new', undefined];
  assert.equal(sheet.findCell(1, 1), first);
  assert.equal(first.value, null);
  assert.equal(first.font.bold, true);
  assert.equal(first.note, 'Keep note');
  assert.equal(sheet.rowCount, 4);
  assert.equal(sheet.findCell(4, 1).value, null);
  assert.deepEqual(column.values, [, , 'keep', 'new']);
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('A1').value, null);
  assert.equal(copy.getCell('A1').font.bold, true);
  assert.equal(copy.getCell('A1').note, 'Keep note');
  assert.deepEqual(copy.getColumn(1).values, [, , 'keep', 'new']);
});

test('one-based column clears use the merged master and validate later values before editing', () => {
  const sheet = new Workbook().addWorksheet('Data');
  const col = sheet.getColumn('C');
  sheet.getCell('B2').value = 'Title';
  sheet.mergeCells('B2:C3');
  const sparse = [];
  sparse[3] = undefined;
  sparse[8] = Infinity;
  assert.throws(() => {
    col.values = sparse;
  }, TypeError);
  assert.equal(sheet.getCell('B2').value, 'Title');
  assert.equal(storedRow(sheet, 3), undefined);
  sparse[8] = 'last';
  col.values = sparse;
  assert.equal(sheet.getCell('B2').value, null);
  assert.equal(sheet.getCell('C3').master.address, 'B2');
  assert.equal(sheet.findRow(1), undefined);
  assert.equal(sheet.findRow(7), undefined);
  assert.equal(sheet.getCell('C8').value, 'last');
});

test('document export retains rows containing blank cell handles for exactly one transfer', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getRow(1);
  sheet.getCell('A2');
  sheet.getCell('B3').value = undefined;
  sheet.getCell('C4').value = null;
  sheet.getCell('D6').value = 'old';
  sheet.getCell('D6').value = null;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet();
  assert.equal(loaded.rowCount, 6);
  assert.equal(loaded.actualRowCount, 0);
  assert.equal(loaded.findRow(1), undefined);
  assert.equal(loaded.findRow(5), undefined);
  for (const row of [2, 3, 4, 6]) assert.equal(loaded.findRow(row).cellCount, 0);
  const second = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(second.getWorksheet().rowCount, 0);
});

test('resetting a column keeps worksheet bindings and existing cells through model copies', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Reset');
  const column = sheet.getColumn(1);
  column.defn = {
    header: 'Code',
    key: 'code',
    hidden: true,
    width: 18,
    outlineLevel: 2,
    style: { numFmt: '0.0' },
  };
  sheet.setColumnKey('alias', column);
  const header = sheet.getCell('A1');
  for (const reset of [null, undefined, false, 0, '']) {
    column.defn = reset;
    assert.equal(column.header, undefined);
    assert.equal(column.key, undefined);
    assert.equal(column.width, undefined);
    assert.equal(column.hidden, true);
    assert.equal(column.outlineLevel, 0);
    assert.equal(column.numFmt, undefined);
    assert.equal(sheet.getColumnKey('code'), column);
    assert.equal(sheet.getColumnKey('alias'), column);
    assert.equal(sheet.getCell('A1'), header);
    assert.equal(header.value, 'Code');
    assert.equal(header.numFmt, '0.0');
  }
  const row = sheet.addRow({ code: 7 });
  assert.equal(row.getCell('alias').value, 7);
  assert.equal(row.getCell(1).numFmt, undefined);
  const clone = new Workbook();
  clone.model = book.model;
  const copied = clone.getWorksheet();
  assert.equal(copied.getColumn('code').key, undefined);
  assert.equal(copied.getColumn('code').hidden, true);
  assert.equal(copied.addRow({ alias: 8 }).getCell(1).value, 8);
  const saved = (await new Workbook().xlsx.load(await clone.xlsx.writeBuffer())).getWorksheet();
  assert.equal(saved.getColumn(1).hidden, true);
  assert.equal(saved.getCell('A2').value, 7);
  assert.equal(saved.getCell('A3').value, 8);
  assert.equal(saved.getColumnKey('code'), undefined);
});

test('a reset never restores a deleted key or steals a changed binding', () => {
  const sheet = new Workbook().addWorksheet();
  const source = sheet.getColumn(1);
  const target = sheet.getColumn(2);
  source.defn = { key: 'deleted' };
  sheet.deleteColumnKey('deleted');
  source.defn = undefined;
  assert.equal(sheet.getColumnKey('deleted'), undefined);
  source.defn = { key: 'rebound' };
  sheet.setColumnKey('rebound', target);
  source.defn = null;
  assert.equal(sheet.getColumnKey('rebound'), target);
  assert.equal(sheet.addRow({ rebound: 'B' }).getCell(2).value, 'B');

  source.defn = { key: 'regular', hidden: true };
  source.defn = {};
  assert.equal(source.width, 9);
  assert.equal(source.hidden, false);
  assert.equal(sheet.getColumnKey('regular'), undefined);
  sheet.columns = [{ key: 'new' }];
  assert.throws(() => {
    source.defn = null;
  }, /Detached column/);
  assert.equal(sheet.getColumn('new').number, 1);
});

test('column equivalence compares nested style fields independently of insertion order', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Styles');
  const left = sheet.getColumn(1);
  const right = sheet.getColumn(2);
  left.defn = { key: 'first', header: 'A', width: 15 };
  right.defn = { key: 'other', header: 'B', width: 15 };
  left.style = {
    font: { bold: true, italic: true, color: { argb: 'FF123456' } },
    border: { bottom: { style: 'thin', color: { theme: 1, tint: 0.2 } } },
    alignment: { horizontal: 'center', vertical: 'middle' },
  };
  right.style = {
    alignment: { vertical: 'middle', horizontal: 'center' },
    border: { bottom: { color: { tint: 0.2, theme: 1 }, style: 'thin' } },
    font: { color: { argb: 'FF123456' }, italic: true, bold: true },
  };
  assert.equal(left.equivalentTo(right), true);
  assert.equal(right.equivalentTo(left), true);
  right.font.color.argb = 'FF234567';
  assert.equal(left.equivalentTo(right), false);
  right.font.color.argb = 'FF123456';
  const copy = new Workbook();
  copy.model = book.model;
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const current of [copy, loaded]) {
    const [a, b] = current.getWorksheet().columns;
    assert.equal(a.equivalentTo(b), true);
  }
});

test('column equivalence respects field presence, gradient order and live edits', () => {
  const sheet = new Workbook().addWorksheet();
  const left = sheet.getColumn(1);
  const right = sheet.getColumn(2);
  assert.equal(left.equivalentTo(right), true);
  left.style = { font: undefined };
  assert.equal(left.equivalentTo(right), false);
  left.style = { font: { italic: undefined } };
  right.style = { font: {} };
  assert.equal(left.equivalentTo(right), false);
  delete left.font.italic;
  assert.equal(left.equivalentTo(right), true);
  const stops = [
    { position: 0, color: { argb: 'FF112233' } },
    { position: 1, color: { argb: 'FF445566' } },
  ];
  left.fill = { type: 'gradient', gradient: 'angle', degree: 45, stops };
  right.fill = { type: 'gradient', gradient: 'angle', degree: 45, stops: structuredClone(stops) };
  assert.equal(left.equivalentTo(right), true);
  right.fill.stops.reverse();
  assert.equal(left.equivalentTo(right), false);
});

test('column equivalence sees clears before the first style read and original color text', () => {
  const sheet = new Workbook().addWorksheet();
  const a = sheet.getColumn(1);
  const b = sheet.getColumn(2);
  a.numFmt = undefined;
  assert.equal(a.equivalentTo(b), false);
  b.style = { numFmt: undefined };
  assert.equal(a.equivalentTo(b), true);
  a.font = { color: { argb: 'ff123abc' } };
  b.font = { color: { argb: 'FF123ABC' } };
  assert.equal(a.equivalentTo(b), false);
  b.font.color.argb = 'ff123abc';
  assert.equal(a.equivalentTo(b), true);
});

test('column equivalence reads shared fields without invoking serialization hooks', () => {
  const sheet = new Workbook().addWorksheet();
  const a = sheet.getColumn(1);
  const b = sheet.getColumn(2);
  const toJSON = () => assert.fail('column equivalence must not serialize a live font');
  a.font = { bold: true, toJSON };
  b.font = { toJSON, bold: true };
  a.font.extra = a.font;
  b.font.extra = b.font;
  assert.equal(a.equivalentTo(b), true);
  b.font.bold = false;
  assert.equal(a.equivalentTo(b), false);
});

test('column strings distinguish omitted headers, empty strings and empty header lists', () => {
  const column = new Workbook().addWorksheet().getColumn(1);
  assert.equal(column.toString(), '{"headers":[null]}');
  column.header = '';
  assert.equal(column.toString(), '{"headers":[""]}');
  const lines = [];
  column.header = lines;
  assert.equal(column.toString(), '{}');
  column.key = 'code';
  column.width = 15;
  assert.equal(column.toString(), '{"key":"code","width":15}');
  lines.push('A', 'B');
  assert.equal(column.toString(), '{"key":"code","width":15,"headers":["A","B"]}');
});

test('column definitions share the assigned style and cells inherit current fields', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Amounts');
  const column = sheet.getColumn(1);
  const style = { font: { bold: true }, numFmt: '0.0' };
  column.defn = { header: 'Amount', key: 'amount', style };
  assert.equal(column.style, style);
  assert.equal(column.defn.style, style);
  assert.equal(sheet.getCell('A1').font, style.font);
  style.font.italic = true;
  style.numFmt = '0.00';
  sheet.addRow({ amount: 2 });
  assert.equal(sheet.getCell('A2').font, style.font);
  for (const current of [
    sheet,
    (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet(),
  ]) {
    assert.equal(current.getColumn(1).numFmt, '0.00');
    assert.equal(current.getCell('A1').numFmt, '0.0');
    assert.equal(current.getCell('A2').numFmt, '0.00');
    assert.equal(current.getCell('A2').value, 2);
    for (const address of ['A1', 'A2']) assert.equal(current.getCell(address).font.italic, true);
  }

  const replacement = { font: { underline: true } };
  column.defn = { key: 'revised', style: replacement };
  sheet.addRow({ revised: 3 });
  style.font.italic = false;
  assert.equal(sheet.getCell('A1').font.italic, false);
  assert.equal(sheet.getCell('A3').font, replacement.font);
  assert.equal(column.style, replacement);
  assert.equal(sheet.getColumnKey('amount'), undefined);
});

test('column definitions capture style once and reject invalid replacements before changing keys', () => {
  const sheet = new Workbook().addWorksheet();
  const column = sheet.getColumn(1);
  const style = { font: { bold: true } };
  let reads = 0;
  column.defn = {
    key: 'original',
    header: 'Initial',
    get style() {
      assert.equal(++reads, 1);
      return style;
    },
  };
  assert.equal(reads, 1);
  for (const invalid of [{ font: { size: -1 } }, { numFmt: {} }]) {
    assert.throws(() => {
      column.defn = { key: 'changed', header: 'Edited', style: invalid };
    });
    assert.equal(sheet.getColumnKey('changed'), undefined);
    assert.equal(sheet.getColumnKey('original'), column);
    assert.equal(column.style, style);
    assert.equal(sheet.getCell('A1').value, 'Initial');
  }
});

test('multi-line headers share metadata until reassigned, independently of cell edits', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  const lines = ['First', 'Second'];
  sheet.columns = [{ header: lines, key: 'label' }, { key: 'again' }];
  const column = sheet.getColumn('label');
  const other = sheet.getColumn('again');
  other.header = lines;
  assert.equal(column.header, lines);
  assert.equal(column.headers, lines);
  assert.equal(column.defn.header, lines);
  assert.equal(other.header, lines);
  lines[0] = 'Revised';
  column.headers[1] = 'Edited';
  lines.push('Third');
  assert.equal(other.headerCount, 3);
  assert.deepEqual(other.headers, ['Revised', 'Edited', 'Third']);
  assert.equal(sheet.getCell('A1').value, 'First');
  assert.equal(sheet.getCell('B2').value, 'Second');
  assert.equal(sheet.findRow(3), undefined);
  const snapshot = sheet.model;
  other.header = other.header;
  assert.equal(sheet.getCell('B3').value, 'Third');
  assert.equal(sheet.findCell(3, 1), undefined);
  lines[2] = 'Later';
  assert.equal(snapshot.cols[0].header[2], 'Third');
  assert.equal(sheet.getCell('B3').value, 'Third');
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('A1').value, 'First');
  assert.equal(copy.getCell('B1').value, 'Revised');
  assert.equal(copy.getCell('B3').value, 'Third');
  assert.equal(copy.getColumn(2).header, undefined);
});

test('header writes capture each line once and validate before touching columns or cells', () => {
  const sheet = new Workbook().addWorksheet();
  let reads = 0;
  const lines = ['initial', 'second'];
  Object.defineProperty(lines, 0, {
    get() {
      return ++reads === 1 ? 'captured' : 'changed';
    },
  });
  sheet.columns = [{ header: lines, key: 'stable' }];
  const col = sheet.getColumn('stable');
  assert.equal(reads, 1);
  assert.equal(sheet.getCell('A1').value, 'captured');
  assert.equal(col.header[0], 'changed');
  const invalid = ['new', 42];
  assert.throws(() => {
    col.header = invalid;
  });
  assert.throws(() => {
    col.defn = { header: invalid, key: 'new' };
  });
  assert.equal(sheet.getColumn('stable'), col);
  assert.equal(col.header, lines);
  assert.equal(sheet.getCell('A1').value, 'captured');
  assert.equal(sheet.getCell('A2').value, 'second');
});

test('reassigning edited headers validates every line before publishing and keeps lower cells', () => {
  const sheet = new Workbook().addWorksheet('Lines');
  const header = ['a', 'b', 'c'];
  const column = sheet.getColumn(1);
  column.defn = { key: 'title', header };
  header[0] = 'new';
  header[2] = 42;
  assert.throws(() => {
    column.header = header;
  });
  assert.throws(() => sheet.model);
  assert.equal(sheet.getCell('A1').value, 'a');
  assert.equal(sheet.getCell('A3').value, 'c');
  header.pop();
  column.header = header;
  assert.equal(sheet.getCell('A1').value, 'new');
  assert.equal(sheet.getCell('A3').value, 'c');
  sheet.getCell('A1').value = 'manual';
  sheet.spliceColumns(1, 0, ['new column']);
  assert.equal(sheet.getColumn('title').headers, header);
  assert.equal(sheet.getCell('B1').value, 'manual');
});

function bindings(sheet) {
  const result = [];
  sheet.eachColumnKey((column, key) => {
    assert.equal(column, sheet.getColumn(column.number));
    result.push([key, column.number]);
  });
  return result;
}

test('model round trips preserve removed keys, alias targets and keyed import positions', () => {
  for (const target of ['self', 'other', 'workbook']) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Keys');
    sheet.columns = [
      { key: 'first', width: 11 },
      { key: 'later', width: 22 },
    ];
    const previous = sheet.getColumn(2);
    sheet.setColumnKey('alias', previous);
    sheet.deleteColumnKey('first');
    sheet.setColumnKey('later', sheet.getColumn(1));
    const snapshot = sheet.model;
    let restored = sheet;
    if (target === 'workbook') {
      book.model = book.model;
      restored = book.getWorksheet('Keys');
    } else {
      if (target === 'other') restored = new Workbook().addWorksheet('Keys');
      restored.model = snapshot;
    }
    assert.deepEqual(bindings(restored), [
      ['later', 1],
      ['alias', 2],
    ]);
    assert.notEqual(restored.getColumnKey('alias'), previous);
    assert.equal(restored.getColumnKey('first'), undefined);
    assert.equal(restored.getColumn(2).key, 'later');
    assert.deepEqual(
      restored.addRow({ first: 'ignored', later: 'left', alias: 'right' }).values.slice(1),
      ['left', 'right'],
    );
    snapshot.columnKeys[0][1] = 2;
    assert.equal(restored.getColumnKey('later').number, 1);
    assert.throws(() => restored.setColumnKey('alias', previous), RangeError);
  }
});

test('default column models remain editable and empty key overrides stay empty', () => {
  const sheet = new Workbook().addWorksheet('Keys');
  sheet.columns = [{ key: '10' }, { key: '2' }, { key: 'name' }];
  const model = sheet.model;
  assert.equal(Object.hasOwn(model, 'columnKeys'), false);
  model.cols[2].key = 'changed';
  sheet.model = model;
  assert.deepEqual(bindings(sheet), [
    ['2', 2],
    ['10', 1],
    ['changed', 3],
  ]);
  for (const key of ['changed', '10', '2']) sheet.deleteColumnKey(key);
  assert.deepEqual(sheet.model.columnKeys, []);
  sheet.model = sheet.model;
  assert.deepEqual(bindings(sheet), []);
  assert.equal(sheet.addRow({ changed: 'ignored' }).hasValues, false);
});

test('model key order survives reinsertion, numeric names and special property names', () => {
  const sheet = new Workbook().addWorksheet('Keys');
  sheet.columns = [{ key: 'first' }, { key: 'second' }];
  sheet.deleteColumnKey('first');
  sheet.setColumnKey('first', sheet.getColumn(1));
  sheet.model = sheet.model;
  assert.deepEqual(bindings(sheet), [
    ['second', 2],
    ['first', 1],
  ]);
  for (const key of ['__proto__', 'constructor', '2', '01'])
    sheet.setColumnKey(key, sheet.getColumn(1));
  const before = bindings(sheet);
  sheet.model = JSON.parse(JSON.stringify(sheet.model));
  assert.deepEqual(bindings(sheet), before);
  assert.equal(
    sheet.addRow({ ['__proto__']: 'a', first: 'old', constructor: 'b', '01': 'last' }).getCell(1)
      .value,
    'last',
  );
});

test('malformed key registries fail before replacing live worksheet or workbook handles', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Keys');
  sheet.columns = [{ key: 'keep' }];
  const column = sheet.getColumn(1);
  const row = sheet.addRow({ keep: 'still here' });
  for (const invalid of [
    null,
    {},
    ['bad'],
    [null],
    [['a']],
    [['a', 1, 'extra']],
    [['', 1]],
    [[5, 1]],
    [['a', 0]],
    [['a', 2]],
    [['a', '1']],
    [['a', 1.1]],
    [
      ['a', 1],
      ['a', 1],
    ],
  ]) {
    const model = book.model;
    model.worksheets[0].columnKeys = invalid;
    assert.throws(() => {
      sheet.model = model.worksheets[0];
    }, /column key/i);
    assert.throws(() => {
      book.model = model;
    }, /column key/i);
    assert.equal(book.getWorksheet('Keys'), sheet);
    assert.equal(sheet.getColumnKey('keep'), column);
    assert.equal(sheet.getRow(1), row);
    assert.equal(row.getCell('keep').value, 'still here');
  }
});

test('sparse column model ranges bind aliases to gaps and targets inside runs', () => {
  const sheet = new Workbook().addWorksheet('Keys');
  const model = sheet.model;
  model.cols = [
    { min: 3, max: 4, width: 30, hidden: true },
    { min: 7, max: 7, width: 10 },
  ];
  model.columnKeys = [
    ['gap', 2],
    ['run', 4],
    ['end', 7],
  ];
  sheet.model = model;
  const row = sheet.addRow({ gap: 'B', run: 'D', end: 'G' });
  assert.deepEqual(
    [2, 4, 7].map((n) => row.getCell(n).value),
    ['B', 'D', 'G'],
  );
  assert.equal(sheet.getColumnKey('run').width, 30);
  assert.equal(sheet.getColumnKey('gap').width, undefined);
  sheet.model = sheet.model;
  assert.deepEqual(bindings(sheet), model.columnKeys);
});

test('a model replacement during a key walk updates pending lookups but not the original key list', () => {
  const sheet = new Workbook().addWorksheet('Keys');
  sheet.columns = [{ key: 'first' }, { key: 'second' }, { key: 'third' }];
  const replacement = new Workbook().addWorksheet('Keys');
  replacement.columns = [{ key: 'next' }, { key: 'last' }];
  replacement.setColumnKey('second', replacement.getColumn(1));
  const outer = [];
  let inner;
  sheet.eachColumnKey((col, key) => {
    outer.push([key, col?.number]);
    if (key === 'first') {
      sheet.model = replacement.model;
      inner = bindings(sheet);
    }
  });
  assert.deepEqual(outer, [
    ['first', 1],
    ['second', 1],
    ['third', undefined],
  ]);
  assert.deepEqual(inner, [
    ['next', 1],
    ['last', 2],
    ['second', 1],
  ]);
});

test('reusing a deleted key keeps the active owner without losing the old declaration', () => {
  const sheet = new Workbook().addWorksheet('Keys');
  sheet.columns = [{ key: 'old' }, { key: 'current' }];
  sheet.deleteColumnKey('old');
  sheet.getColumn(2).key = 'old';
  const model = sheet.model;
  assert.deepEqual(model.columnKeys, [['old', 2]]);
  sheet.model = model;
  assert.deepEqual(
    sheet.columns.map((column) => column.key),
    ['old', 'old'],
  );
  assert.deepEqual(bindings(sheet), [['old', 2]]);
  assert.equal(sheet.addRow({ old: 'right' }).getCell(2).value, 'right');
  delete model.columnKeys;
  assert.throws(() => {
    sheet.model = model;
  }, /duplicate column key/i);
  assert.throws(() => {
    sheet.columns = [{ key: 'same' }, { key: 'same' }];
  }, /duplicate column key/i);
  assert.equal(sheet.getColumnKey('old'), sheet.getColumn(2));
});
