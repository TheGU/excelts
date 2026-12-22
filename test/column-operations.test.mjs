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
  assert.deepEqual(after, [['new', 2]]);
  sheet.columns = [{ key: 'only' }];
  sheet.eachColumnKey((c, k) => assert.equal(k, 'only'));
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
  assert.equal(sheet.findRow(3), undefined);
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
