import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

test('a successful row replacement detaches old cells, a failed one preserves them', () => {
  const row = new Workbook().addWorksheet().addRow([1, 2, 3]);
  const first = row.getCell(1);
  row.values = [undefined, 8];
  assert.equal(row.findCell(1), undefined);
  assert.notEqual(row.getCell(1), first);
  const second = row.getCell(2);
  assert.deepEqual(row.values, [, , 8]);
  assert.throws(() => {
    row.values = [4, NaN];
  }, TypeError);
  assert.equal(row.getCell(2), second);
  assert.deepEqual(row.values, [, , 8]);
  row.values = [];
  assert.deepEqual(row.values, []);
});

test('sparse and record rows distinguish allocated cells from populated ones', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: 'a' }, { key: 'b' }, { key: 'c' }];
  const row = sheet.addRow([]);
  row.values = { b: 'B', c: 'C' };
  assert.deepEqual(row.values, [, , 'B', 'C']);
  assert.equal(row.cellCount, 3);
  assert.equal(row.actualCellCount, 2);
  row.values = [, false, , 0, null];
  assert.equal(row.cellCount, 4);
  assert.equal(row.actualCellCount, 2);
  assert.equal(row.findCell(2), undefined);
  const visited = [];
  row.eachCell({ includeEmpty: true }, (cell, col) => {
    visited.push([col, cell.value]);
    if (col === 1) row.getCell(5).value = 'later';
  });
  assert.deepEqual(visited, [
    [1, false],
    [2, null],
    [3, 0],
    [4, null],
  ]);
  assert.equal(row.findCell(2), row.getCell(2));
  for (const n of [0, 1.5, 16385, NaN]) assert.throws(() => row.findCell(n));
});

test('getRows validates the whole range, returns existing rows and fills gaps', () => {
  const sheet = new Workbook().addWorksheet();
  const third = sheet.getRow(3);
  third.values = [1];
  assert.deepEqual(sheet.getRows(2, 2), [sheet.getRow(2), third]);
  assert.equal(sheet.getRows(1, 0), undefined);
  assert.equal(sheet.getRows(1, -1), undefined);
  for (const [start, length] of [
    [0, 1],
    [2, 1.1],
    [1, NaN],
    [1048576, 2],
  ]) {
    assert.throws(() => sheet.getRows(start, length), RangeError);
  }
  assert.equal(sheet.rowCount, 3);
  assert.equal(sheet.actualRowCount, 1);
  assert.equal(sheet.findRow(1), undefined);
  const visits = [];
  sheet.eachRow({ includeEmpty: true }, (row, n) => {
    visits.push([n, row.hasValues]);
    if (n === 1) sheet.getRow(4);
  });
  assert.deepEqual(visits, [
    [1, false],
    [2, false],
    [3, true],
  ]);
  assert.equal(sheet.rowCount, 4);
});

test('addRows skips array holes and appends explicit empty rows within the grid', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getRow(1048573);
  const batch = [];
  batch[1] = [1];
  batch[3] = undefined;
  batch[5] = [2];
  const result = sheet.addRows(batch);
  assert.deepEqual(
    result.map((r) => r.number),
    [1048574, 1048575, 1048576],
  );
  assert.deepEqual(
    result.map((r) => r.values),
    [[, 1], [], [, 2]],
  );
  assert.deepEqual(sheet.addRows(Array(3)), []);
  assert.throws(() => sheet.addRows([, [3]]), RangeError);
  assert.equal(sheet.actualRowCount, 2);
});

test('i+ copies styles through sparse gaps after validating the complete batch', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getColumn(2).numFmt = '0.00';
  const source = sheet.addRow([1, , , 4]);
  source.height = 19;
  source.font = { bold: true };
  source.getCell(4).font = { italic: true };
  assert.throws(() => sheet.addRows([[1, 2], [NaN]], 'i+'), TypeError);
  assert.equal(sheet.lastRow, source);
  assert.equal(source.findCell(2), undefined);
  const rows = sheet.addRows(
    [
      [1, 2],
      [3, 4],
    ],
    'i+',
  );
  for (const row of [source, ...rows]) {
    assert.equal(row.height, 19);
    assert.equal(row.findCell(2).numFmt, '0.00');
    assert.equal(row.findCell(2).font.bold, true);
    assert.equal(row.findCell(3).font.bold, true);
    assert.equal(row.findCell(4).font.italic, true);
  }
  assert.equal(rows[1].actualCellCount, 2);
  assert.equal(rows[1].getCell(4).value, null);
});

test('appended rows inherit merged followers without links or copied values', async () => {
  for (const range of ['B1:D1', 'B1:D2']) {
    for (const value of ['heading', null]) {
      const book = new Workbook();
      const sheet = book.addWorksheet();
      sheet.getCell('B1').value = value;
      sheet.getCell('B1').font = { bold: true };
      sheet.mergeCells(range);
      const row = sheet.addRow([1, 2, 3, 4], 'i');
      assert.equal(row.getCell(3).font.bold, true);
      assert.equal(row.getCell(4).font.bold, true);
      assert.equal(
        row.getCell(2).font?.bold,
        range === 'B1:D1' && value === null ? undefined : true,
      );
      assert.equal(row.getCell(3).isMerged, false);
      assert.equal(row.getCell(3).value, 3);
      const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
      assert.equal(copy.getWorksheet().getRow(row.number).getCell(3).font.bold, true);
    }
  }
});
