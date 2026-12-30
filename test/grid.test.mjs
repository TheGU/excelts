import { storedCell, storedRow } from './sparse-handles.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

test('sparse grid queries distinguish occupied columns, last coordinate and absent entries', () => {
  const sheet = new Workbook().addWorksheet();
  assert.equal(sheet.lastColumn, undefined);
  assert.equal(sheet.lastRow, undefined);
  assert.equal(sheet.findCell('Z99'), undefined);
  assert.equal(sheet.rowCount, 0);
  sheet.getCell('C3').value = 5;
  sheet.getCell('C4').value = 7;
  sheet.getCell('A4').value = 'A';
  sheet.getRow(7);
  sheet.getColumn(6);
  assert.equal(sheet.columnCount, 3);
  assert.equal(sheet.actualColumnCount, 2);
  assert.equal(sheet.lastColumn.letter, 'C');
  assert.equal(sheet.lastRow.number, 7);
  assert.equal(sheet.findCell(3, 3), sheet.getCell('C3'));
  assert.equal(sheet.findCell('B4'), undefined);
  assert.deepEqual(
    sheet.findRows(1, 9).map((row) => row.number),
    [, , 3, 4, , , 7],
  );
  assert.deepEqual(sheet.getSheetValues(), [, , , [, , , 5], [, 'A', , 7], , , []]);
  assert.deepEqual(sheet.findRows(12, 2), []);
  assert.equal(sheet.findRow(2), undefined);
  assert.equal(sheet.hasMerges, false);
  sheet.mergeCells('A8:C9');
  assert.equal(sheet.hasMerges, true);
});

test('addRows validates an entire batch before attaching rows', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ key: 'name', header: 'Name' }];
  const rows = sheet.addRows([['one'], { name: 'two' }]);
  assert.equal(rows[1], sheet.lastRow);
  assert.deepEqual(sheet.getSheetValues(), [, [, 'Name'], [, 'one'], [, 'two']]);
  assert.throws(() => sheet.addRows([['new'], [Infinity]]));
  assert.equal(sheet.rowCount, 3);
  assert.equal(sheet.findRow(4), undefined);
});

test('two-coordinate cell access prioritizes decimal coordinates and accepts letter keys', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Grid');
  assert.equal(sheet.findCell('2', '3'), undefined);
  assert.equal(sheet.rowCount, 0);
  const cell = sheet.getCell('2', '3');
  cell.value = 'stored';
  for (const pair of [
    [2, 3],
    ['2', 3],
    [2, '3'],
    [2, 'C'],
    ['2', 'c'],
  ]) {
    assert.equal(sheet.getCell(...pair), cell);
    assert.equal(sheet.findCell(...pair), cell);
  }
  assert.equal(sheet.getCell('$C$2'), cell);
  assert.equal(sheet.getCell('$C$2', undefined), cell);
  sheet.getColumn(1).key = 'C';
  sheet.getColumn(4).key = '3';
  for (const [key, address] of [
    ['C', 'A2'],
    ['3', 'C2'],
  ]) {
    const keyed = sheet.getCell('2', key);
    assert.equal(keyed, sheet.getCell(address));
    assert.equal(sheet.findCell(2, key), keyed);
  }
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().findCell('2', '3').value, 'stored');
});

test('decimal worksheet coordinates stay positional when row keys are rebound or restored', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Keyed');
  sheet.columns = [{ key: 'item' }, { key: '03' }, { key: 'qty' }, { key: '3' }];
  sheet.addRow({ item: 'order', qty: 2, 3: 'keyed' });
  sheet.getCell(1, '3').value = 4;
  assert.deepEqual(sheet.getRow(1).values.slice(1), ['order', , 4, 'keyed']);
  for (const target of [4, 1]) {
    sheet.setColumnKey('3', sheet.getColumn(target));
    sheet.model = sheet.model;
    const row = sheet.getRow(1);
    assert.equal(sheet.getColumn('3'), sheet.getColumn(target));
    assert.equal(row.getCell('3'), row.getCell(target));
    for (const n of [1, '1']) {
      assert.equal(sheet.findCell(n, '3'), row.getCell(3));
      assert.equal(sheet.getCell(n, '3'), row.getCell(3));
      assert.equal(sheet.getCell(n, '03'), row.getCell(2));
    }
  }
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('C1').value, 4);
  assert.equal(copy.getCell('D1').value, 'keyed');
});

test('new cells extend the public column list until definitions are replaced', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.findCell('F1');
  assert.equal(sheet.columns.length, 0);
  const blank = sheet.getCell('D2');
  assert.equal(sheet.columnCount, 0);
  const first = sheet.columns;
  assert.equal(first.length, 4);
  assert.equal(first[3], sheet.getColumn(4));
  const row = sheet.addRow([1, , 3, , , 6]);
  assert.equal(sheet.columns.length, 6);
  assert.equal(first.length, 6);
  assert.equal(sheet.columns, first);
  assert.equal(sheet.columns[0], first[0]);
  assert.throws(() => first.pop(), TypeError);
  row.values = [1];
  assert.equal(sheet.columns.length, 6);
  sheet.columns = [{ width: 15 }];
  assert.equal(sheet.getCell('D2'), blank);
  assert.notEqual(sheet.columns, first);
  assert.equal(first.length, 6);
  assert.equal(sheet.columns.length, 1);
  assert.equal(sheet.columns[0].width, 15);
  row.getCell(5).value = 'fresh';
  assert.equal(sheet.columns.length, 5);
  assert.throws(() => (first[3].key = 'old'), /Detached/);
});

test('column handles record published cells, row replacements, merges and row edits', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const row = sheet.getRow(3);
  row.values = [1, , , 4];
  assert.equal(sheet.columns.length, 4);
  row.splice(1, 0, 'x');
  assert.equal(sheet.columns.length, 5);
  sheet.insertRow(2, [1, , , , , 6]);
  assert.equal(sheet.columns.length, 6);
  sheet.mergeCells('G1:J2');
  assert.equal(sheet.columns.length, 10);
  sheet.unMergeCells('G1:J2');
  assert.equal(sheet.columns.length, 10);
  const tail = sheet.columns[9];
  sheet.setColumnKey('price', tail);
  tail.width = 18;
  sheet.addRow({ price: 10 });
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal(copy.getWorksheet().getColumnKey('price').number, 10);
  const loaded = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(loaded.columns.length, 10);
  assert.equal(loaded.columns[9].width, 18);
  assert.equal(loaded.lastRow.getCell(10).value, 10);
});

test('failed row edits and detached rows cannot extend the public column list', () => {
  const sheet = new Workbook().addWorksheet();
  const original = sheet.addRow([1]);
  assert.throws(() => sheet.addRows([[1, 2, 3], [NaN]]));
  assert.throws(() => sheet.insertRows(1, [[1, 2, 3], [NaN]]));
  assert.throws(() => {
    original.values = [1, 2, 3, NaN];
  });
  assert.equal(sheet.columns.length, 1);
  sheet.spliceRows(1, 1);
  original.getCell(12);
  assert.equal(sheet.columns.length, 1);
});

test('a retained column list grows after splices and observes new definition edits', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Live');
  sheet.getCell('C1').value = 'old';
  const columns = sheet.columns;
  columns[2].font = { bold: true };
  sheet.spliceColumns(2, 0, ['new']);
  assert.equal(sheet.columns, columns);
  assert.equal(columns.length, 5);
  assert.equal(columns[3].font.bold, true);
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('D1').value, 'old');
  assert.equal(copy.columns[3].font.bold, true);
});

test('implicit column edits remain visible to models and readers without an explicit lookup', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Wide');
  sheet.getCell('D1').value = 'last';
  sheet.columns[2].hidden = true;
  sheet.columns[1].width = 18;
  sheet.columns[0].font = { bold: true };
  assert.equal(sheet.model.cols.length, 3);
  const copy = new Workbook();
  copy.model = book.model;
  for (const current of [copy, await new Workbook().xlsx.load(await book.xlsx.writeBuffer())]) {
    const columns = current.getWorksheet().columns;
    assert.equal(columns.length, 4);
    assert.equal(columns[0].font.bold, true);
    assert.equal(columns[1].width, 18);
    assert.equal(columns[2].hidden, true);
  }
});

test('sparse implicit columns stay out of models and exports until configured', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Edge');
  sheet.getCell('XFD1').value = 'last';
  assert.equal(sheet.existingColumn(16384), undefined);
  assert.equal(sheet.model.cols.length, 0);
  const firstSave = await book.xlsx.writeBuffer();
  assert.equal(sheet.existingColumn(16384), undefined);
  assert.equal(sheet.columns.length, 16384);
  assert.equal(sheet.getRow(1).allocatedCells().length, 1);
  assert.equal(sheet.model.cols.length, 0);
  const copy = (await new Workbook().xlsx.load(firstSave)).getWorksheet();
  assert.equal(copy.columns.length, 16384);
  assert.equal(copy.findCell('XFC1'), undefined);
  assert.equal(copy.columns[16383].number, 16384);
});

test('canonical column coordinates take priority at both grid edges without allocating gaps', () => {
  const sheet = new Workbook().addWorksheet();
  const alias = sheet.getColumn(2);
  for (const key of ['1', '16384', '0', '01', '16385', 'A']) sheet.setColumnKey(key, alias);
  sheet.getCell('B9').value = 'keyed';
  for (const [key, address] of [
    ['1', 'A9'],
    ['16384', 'XFD9'],
  ]) {
    assert.equal(sheet.findCell(9, key), undefined);
    assert.equal(sheet.getCell(9, key).address, address);
    assert.equal(sheet.findCell('9', key), sheet.getCell(address));
    assert.equal(sheet.getRow(9).getCell(key).value, 'keyed');
  }
  for (const key of ['0', '01', '16385', 'A']) assert.equal(sheet.getCell(9, key).value, 'keyed');
  assert.equal(sheet.getRow(9).findCell(3), undefined);
  assert.equal(sheet.findRow(8), undefined);
  assert.equal(sheet.existingColumn(16384), undefined);
  assert.equal(sheet.columns.length, 16384);
});

test('invalid coordinate pairs never allocate sparse rows', () => {
  const sheet = new Workbook().addWorksheet();
  for (const pair of [[2], [2, undefined]]) {
    assert.throws(() => sheet.getCell(...pair), TypeError);
    assert.throws(() => sheet.findCell(...pair), TypeError);
  }
  for (const pair of [
    [true, 1],
    [1, ['2']],
    [2.5, 3],
    ['2.5', 3],
    ['-2', 1],
    [' 2', 1],
    ['1e2', 1],
    ['2', 0],
    ['0', 2],
    ['A1', 2],
    ['1048577', 1],
    [2, '0'],
    [2, '-2'],
    [2, 'XFE'],
    [2, '16385'],
    [2, '2.0'],
    [2, '1e2'],
    [2, ''],
  ]) {
    assert.throws(() => sheet.getCell(...pair), RangeError);
    assert.throws(() => sheet.findCell(...pair), RangeError);
  }
  assert.equal(sheet.rowCount, 0);
  assert.equal(sheet.columnCount, 0);
  assert.equal(sheet.getCell('1048576', '16384').address, 'XFD1048576');
});

test('worksheet array budgets count through the last merged follower per row', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.addRow(['unmerged']);
  assert.deepEqual(sheet.getSheetValues({ maxMergedCells: 0 }), [, [, 'unmerged']]);
  sheet.mergeCells('B2:C3');
  sheet.mergeCells('E2:F2');
  const values = sheet.getSheetValues({ maxMergedCells: 9 });
  assert.deepEqual(values[2], [, , , null, , , null]);
  assert.deepEqual(values[3], [, , null, null]);
  assert.throws(() => sheet.getSheetValues({ maxMergedCells: 8 }), /merged cell/i);
  assert.throws(() => sheet.getSheetValues({ maxMergedCells: -1 }), RangeError);
  assert.equal(storedRow(sheet, 3), undefined);
});

test('worksheet snapshots reject full-grid expansion while individual rows stay accessible', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('A1:XFD1048576');
  assert.throws(() => sheet.getSheetValues(), /merged cell/i);
  assert.equal(storedRow(sheet, 1048576), undefined);
  const top = sheet.getRow(1).values;
  assert.equal(top.length, 16385);
  assert.equal(1 in top, false);
  assert.equal(top[16384], null);
  assert.equal(storedCell(sheet, 'XFD1'), undefined);
});

test('merged traversal checks the follower budget before invoking callbacks', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('A1:XFD1048576');
  let visits = 0;
  const stop = () => {
    visits++;
    throw new Error('stop');
  };
  assert.throws(() => sheet.eachRow(stop), /merged cell limit/i);
  assert.throws(() => sheet.getColumn(2).eachCell(stop), /merged cell limit/i);
  assert.throws(() => sheet.eachRow({ maxMergedCells: -1 }, stop), /invalid merged cell/i);
  assert.equal(visits, 0);
  assert.throws(() => sheet.eachRow({ maxMergedCells: 2 ** 34 }, stop), /stop/);
  assert.throws(() => sheet.getRow(1).eachCell(stop), /stop/);
  assert.equal(visits, 2);
  assert.equal(storedRow(sheet, 2), undefined);
  assert.equal(storedCell(sheet, 'C1'), undefined);
});

test('merged traversal counts only followers and accepts the exact configured bound', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('C2:D4');
  sheet.mergeCells('G3:G4');
  sheet.mergeCells('A1:A1');
  const rows = [];
  assert.throws(
    () => sheet.eachRow({ maxMergedCells: 5 }, (r) => rows.push(r.number)),
    /merged cell limit/i,
  );
  sheet.getColumn(3).eachCell({ maxMergedCells: 6 }, (c) => rows.push(c.row));
  assert.deepEqual(rows, [2, 3, 4]);
});

test('default cell traversal includes direct links to blank cells', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('D1').merge(sheet.getCell('A1'));
  const seen = [];
  sheet.getRow(1).eachCell((c) => seen.push(c.address));
  assert.deepEqual(seen, ['D1']);
});

test('sparse callbacks skip destroyed handles and keep gaps empty at worksheet boundaries', () => {
  const s = new Workbook().addWorksheet();
  s.getCell('A1').value = 1;
  s.getCell('XFD1').value = 2;
  s.getCell('A4').value = 3;
  s.getCell('A1048576').value = 4;
  const visited = [];
  s.eachRow((row) =>
    row.eachCell((cell) => {
      visited.push(cell.address);
      if (cell.address === 'A1') {
        s.getCell('XFD1').destroy();
        s.getRow(4).destroy();
        s.getCell('XFC1').value = 5;
        s.getCell('A1048575').value = 6;
      }
    }),
  );
  assert.deepEqual(visited, ['A1', 'XFC1', 'A1048575', 'A1048576']);
  assert.equal(s.findRow(4), undefined);
  assert.equal(s.findCell('XFD1'), undefined);
  assert.equal(s.findCell('C1'), undefined);
  assert.equal(s.findRow(500000), undefined);
});

test('callbacks can fill gaps before and between merge followers', () => {
  const s = new Workbook().addWorksheet();
  s.getCell('A1').value = 'a';
  s.mergeCells('D1:E4');
  const visits = [];
  s.eachRow((row) =>
    row.eachCell((c) => {
      visits.push(c.address);
      if (c.address === 'A1') s.getCell('C1').value = 1;
      if (c.address === 'D2') s.getCell('B3').value = 2;
    }),
  );
  assert.deepEqual(visits, ['A1', 'C1', 'E1', 'D2', 'E2', 'B3', 'D3', 'E3', 'D4', 'E4']);
});
