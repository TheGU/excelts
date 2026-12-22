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
