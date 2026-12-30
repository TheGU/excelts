import { storedCell, storedRow } from './sparse-handles.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { strFromU8, unzipSync } from 'fflate';

test('merge links existing and future cells and serializes one anchor', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const old = sheet.getCell('C3');
  sheet.mergeCells('B2:D4');
  const anchor = sheet.getCell('B2');
  assert.equal(old.master, anchor);
  assert.equal(anchor.isMerged, true);
  sheet.getRow(4).getCell(4).value = 'Total';
  assert.equal(old.value, 'Total');
  assert.equal(sheet.dimensions.range, 'B2:D4');
  assert.equal(sheet.rowCount, 4);
  assert.throws(() => sheet.mergeCells('C4:E6'));
  assert.throws(() => {
    sheet.getRow(2).values = ['lost'];
  });
  const xml = strFromU8(unzipSync(await book.xlsx.writeBuffer())['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<mergeCells count="1"><mergeCell ref="B2:D4"\/><\/mergeCells>/);
  assert.equal(xml.match(/<c /g).length, 1);
  sheet.unMergeCells('C3');
  assert.equal(old.value, null);
  assert.equal(old.isMerged, false);
  assert.equal(anchor.value, 'Total');
  assert.equal(anchor.isMerged, false);
  assert.equal(sheet.dimensions.range, 'B2:B2');
});
test('merges over populated cells and avoids allocating the entire rectangle', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('B2').value = 0;
  sheet.mergeCells('A1:B2');
  assert.equal(sheet.getCell('B2').value, null);
  sheet.unMergeCells('A1');
  assert.equal(sheet.getCell('B2').value, null);
  sheet.mergeCells(3, 1, 1048576, 16384);
  assert.equal(storedRow(sheet, 500000), undefined);
  assert.equal(sheet.getCell('XFD1048576').master, sheet.getCell('A3'));
});

test('blank merge masters keep their serialized range while public dimensions include followers', async () => {
  for (const [area, empty] of [
    ['C1:D1', 'D1:D1'],
    ['C1:C5', 'C2:C5'],
    ['B2:D4', 'B2:D4'],
    ['B2:B2', 'A1:A1'],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet();
    sheet.mergeCells(area);
    const master = sheet.getCell(area.split(':')[0]);
    assert.equal(sheet.dimensions.range, empty);
    master.value = 0;
    assert.equal(sheet.dimensions.range, area);
    master.value = null;
    assert.equal(sheet.dimensions.range, empty);
    const bytes = await book.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.ok(xml.includes('<dimension ref="' + area + '"'));
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet().dimensions.range, empty);
    assert.equal(sheet.dimensions.range, empty);
  }
});

test('sparse vertical merges and formatted or annotated blank masters remain bounded', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('B2:B1048576');
  assert.equal(sheet.dimensions.range, 'B3:B1048576');
  assert.equal(storedRow(sheet, 500000), undefined);
  const master = sheet.getCell('B2');
  master.note = 'Keep this note';
  assert.equal(sheet.dimensions.range, 'B2:B1048576');
  master.note = undefined;
  master.font = { bold: true };
  assert.equal(sheet.dimensions.range, 'B2:B1048576');
});

test('merge metrics count overlapping row and column projections once without creating followers', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('B2:D4');
  sheet.mergeCells('F3:G5');
  sheet.mergeCells('A6:A8');
  sheet.getCell('H4').value = 0;
  sheet.getCell('C8').value = 3;
  sheet.getCell('K2');
  const counts = () => [
    sheet.actualRowCount,
    sheet.actualColumnCount,
    sheet.rowCount,
    sheet.columnCount,
  ];
  assert.deepEqual(counts(), [6, 7, 8, 11]);
  assert.equal(storedRow(sheet, 5), undefined);
  assert.equal(storedCell(sheet, 'D2'), undefined);
  const detail = (row) => [row.hasValues, row.cellCount, row.actualCellCount, row.dimensions];
  assert.deepEqual(detail(sheet.getRow(2)), [true, 11, 2, { min: 3, max: 4 }]);
  assert.deepEqual(detail(sheet.getRow(4)), [true, 8, 6, { min: 2, max: 8 }]);
  assert.deepEqual(detail(sheet.getRow(6)), [false, 1, 0, null]);
  assert.deepEqual(detail(sheet.getRow(7)), [true, 1, 1, { min: 1, max: 1 }]);
  sheet.getCell('D2');
  sheet.getCell('G4');
  assert.deepEqual(counts(), [6, 7, 8, 11]);
  assert.equal(sheet.getRow(4).actualCellCount, 6);
  sheet.getCell('A6').value = false;
  assert.deepEqual(counts(), [7, 7, 8, 11]);
  sheet.unMergeCells('B2');
  assert.deepEqual(counts(), [6, 5, 8, 8]);
});

test('full-sheet merge queries are sparse and last-column vertical merges skip the blank master', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('A1:XFD1048576');
  assert.equal(sheet.actualRowCount, 1048576);
  assert.equal(sheet.actualColumnCount, 16384);
  assert.equal(sheet.columnCount, 16384);
  assert.equal(sheet.getRow(1).actualCellCount, 16383);
  assert.deepEqual(sheet.getRow(1).dimensions, { min: 2, max: 16384 });
  assert.equal(storedCell(sheet, 'B1'), undefined);
  assert.equal(storedRow(sheet, 1048576), undefined);
  sheet.unMergeCells('A1');
  sheet.mergeCells('XFD1:XFD1048576');
  assert.equal(sheet.actualRowCount, 1048575);
  assert.equal(sheet.actualColumnCount, 1);
  assert.equal(sheet.columnCount, 16384);
  assert.equal(sheet.getRow(1).hasValues, false);
  assert.equal(sheet.allocatedRows().length, 1);
  assert.equal(sheet.findRow(1048576).cellCount, 16384);
  assert.equal(sheet.findRow(1048576).allocatedCells().length, 0);
});

test('cleared positions affect the width of newly merged rows even before first access', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('G1:J4');
  sheet.unMergeCells('J4');
  sheet.mergeCells('B1:B3');
  assert.equal(sheet.columnCount, 10);
  assert.equal(sheet.actualColumnCount, 1);
  assert.equal(sheet.allocatedRows().length, 1);
  assert.equal(sheet.getRow(2).cellCount, 10);
  assert.equal(sheet.columnCount, 10);
});

test('unmerge exposes blank handles and keeps occupied counts separate', () => {
  for (const method of ['mergeCells', 'mergeCellsWithoutStyle']) {
    for (const value of [null, 'master']) {
      const sheet = new Workbook().addWorksheet();
      sheet.getCell('G1').value = value;
      const visited = sheet.getCell('H2');
      sheet[method]('G1:J2');
      sheet.unMergeCells('I1');
      assert.equal(sheet.columnCount, value ? 10 : 0);
      assert.equal(sheet.actualColumnCount, value ? 1 : 0);
      assert.equal(sheet.rowCount, 2);
      assert.equal(sheet.actualRowCount, value ? 1 : 0);
      assert.equal(sheet.getRow(1).cellCount, 10);
      assert.equal(sheet.lastRow.cellCount, 10);
      assert.equal(sheet.findCell('H2'), visited);
      assert.equal(visited.master, visited);
      assert.equal(sheet.findCell('F2'), undefined);
      assert.equal(sheet.findCell('J2').value, null);
      assert.equal(sheet.getCell('J2').isMerged, false);
      assert.equal(sheet.findRow(2).actualCellCount, 0);
      assert.deepEqual(sheet.getRow(1).dimensions, value ? { min: 7, max: 7 } : null);
    }
  }
});

test('unmerge keeps full-sheet positions lazy through sparse lookups, models and export', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Sparse');
  sheet.getCell('A1').value = 'top';
  sheet.mergeCells('A1:XFD1048576');
  sheet.unMergeCells('B2');
  assert.equal(sheet.columnCount, 16384);
  assert.equal(sheet.actualColumnCount, 1);
  assert.equal(sheet.allocatedRows().length, 1);
  assert.equal(sheet.getRow(1).allocatedCells().length, 1);
  assert.equal(sheet.model.rows.length, 1);
  assert.equal(sheet.model.rows[0].cells.length, 1);
  const tail = sheet.findRow(1048576);
  assert.equal(tail.cellCount, 16384);
  assert.equal(tail.allocatedCells().length, 0);
  assert.equal(sheet.findCell('XFD1048576'), tail.getCell(16384));
  assert.equal(tail.allocatedCells().length, 1);
  assert.equal(sheet.allocatedRows().length, 2);
  assert.equal(sheet.findRows(500000, 3).filter(Boolean).length, 3);
  assert.equal(sheet.allocatedRows().length, 5);
  const bytes = await book.xlsx.writeBuffer();
  await assert.rejects(new Workbook().xlsx.load(bytes, { limits: { maxEntryBytes: 2 ** 24 } }), {
    code: 'LIMIT',
    limit: 'maxEntryBytes',
  });
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.equal(xml.match(/<c /g).length, 1);
  assert.doesNotMatch(xml, /mergeCells/);
  assert.match(xml, /<row r="500001"\/>/);
  assert.match(xml, /<row r="1048576"\/><\/sheetData>/);
  assert.equal(sheet.allocatedRows().length, 5);
});

test('cleared positions survive sparse workbook and worksheet models and validate before replacement', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Grid');
  sheet.getCell('G1').value = 'total';
  sheet.mergeCells('G1:XFD1048576');
  sheet.unMergeCells('J2');
  const model = sheet.model;
  assert.deepEqual(model.clearedRanges, ['G1:XFD1048576']);
  assert.equal(model.rows.length, 1);
  const copy = new Workbook();
  copy.model = book.model;
  sheet.model = model;
  model.clearedRanges.length = 0;
  for (const current of [sheet, copy.getWorksheet()]) {
    assert.equal(current.columnCount, 16384);
    assert.equal(current.rowCount, 1048576);
    assert.equal(current.allocatedRows().length, 1);
    assert.equal(current.lastRow.cellCount, 16384);
    assert.equal(current.findCell('J2').value, null);
    const held = current.getCell('G1');
    for (const bad of [null, 'B1:E1', [null], ['A0:XFD3'], ['J1:G4'], ['A1:XFE3']]) {
      assert.throws(() => {
        current.model = { ...current.model, clearedRanges: bad };
      });
      assert.equal(current.getCell('G1'), held);
      assert.equal(current.columnCount, 16384);
    }
  }
});

test('unmerge positions survive only committed edits and follow row and column changes', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('C2').value = 'title';
  sheet.mergeCells('C2:F5');
  sheet.unMergeCells('E3');
  assert.throws(() => sheet.insertRow(1, [NaN]));
  assert.throws(() => sheet.spliceColumns(2, 0, [NaN]));
  assert.equal(sheet.rowCount, 5);
  assert.equal(sheet.columnCount, 6);
  sheet.insertRow(1, ['new']);
  assert.equal(sheet.rowCount, 6);
  assert.equal(sheet.findRow(2), undefined);
  assert.equal(sheet.findRow(6).cellCount, 6);
  sheet.spliceColumns(2, 0, ['field']);
  assert.equal(sheet.getRow(3).cellCount, 7);
  assert.equal(sheet.findCell('G6').value, null);
  assert.equal(sheet.findCell('D3').value, 'title');
  sheet.getRow(6).splice(3, 0, 'local');
  assert.equal(sheet.findRow(6).cellCount, 8);
  assert.equal(sheet.findRow(5).cellCount, 7);
  sheet.spliceColumns(2, 1);
  assert.equal(sheet.findRow(5).cellCount, 7);
  assert.equal(sheet.findRow(6).cellCount, 8);
  const row = sheet.getRow(5);
  assert.throws(() => {
    row.values = [NaN];
  });
  assert.equal(row.cellCount, 7);
  row.values = ['only'];
  assert.equal(row.cellCount, 1);
  assert.equal(row.findCell(6), undefined);
  sheet.getRow(4).model = null;
  assert.equal(sheet.getRow(4).cellCount, 0);
  sheet.getRow(6).destroy();
  assert.equal(sheet.findRow(6), undefined);
  assert.equal(sheet.rowCount, 5);
});

test('insert callbacks see shifted cleared rows and a rejected insert keeps the original positions', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('C2:E5');
  sheet.unMergeCells('E5');
  const before = sheet.model.clearedRanges;
  const incoming = [];
  Object.defineProperty(incoming, 0, {
    get() {
      assert.equal(sheet.rowCount, 6);
      assert.equal(sheet.findRow(6).cellCount, 5);
      assert.equal(sheet.findCell('E6').value, null);
      assert.equal(sheet.findRow(2), undefined);
      return NaN;
    },
  });
  assert.throws(() => sheet.insertRow(1, incoming), TypeError);
  assert.equal(sheet.rowCount, 5);
  assert.equal(sheet.findRow(6), undefined);
  assert.equal(sheet.findRow(5).cellCount, 5);
  assert.deepEqual(sheet.model.clearedRanges, before);
});

test('overlapping unmerge selections remember separate areas and restore inherited styles', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getColumn(5).font = { bold: true };
  sheet.getRow(4).numFmt = '0.0';
  sheet.mergeCells('B2:C4');
  sheet.mergeCellsWithoutStyle('E3:F5');
  sheet.unMergeCells('C3:E3');
  assert.equal(sheet.hasMerges, false);
  assert.equal(sheet.findCell('D4'), undefined);
  const blank = sheet.findCell('E4');
  assert.equal(blank.font.bold, true);
  assert.equal(blank.numFmt, '0.0');
  blank.destroy();
  assert.equal(sheet.findCell('E4'), undefined);
  assert.equal(sheet.findCell('F4').value, null);
  sheet.mergeCells('C2:E3');
  sheet.unMergeCells('D2');
  assert.equal(sheet.findCell('D2').value, null);
  assert.equal(sheet.findCell('D4'), undefined);
  assert.equal(sheet.findRow(5).cellCount, 6);
});

test('direct links contribute once even with a null master', () => {
  const sheet = new Workbook().addWorksheet();
  const cell = sheet.getCell('D3');
  cell.merge(sheet.getCell('C2'));
  assert.equal(sheet.actualRowCount, 1);
  assert.equal(sheet.actualColumnCount, 1);
  assert.equal(sheet.getRow(3).actualCellCount, 1);
  assert.equal(sheet.getRow(3).hasValues, true);
  cell.unmerge();
  assert.equal(sheet.actualRowCount, 0);
});

test('one-cell merges reserve their address but only the streaming writer emits a merge', async () => {
  const { stream } = await import('@thegu/excelts');
  for (const streaming of [false, true]) {
    const book = streaming ? new stream.xlsx.WorkbookWriter() : new Workbook();
    const sheet = book.addWorksheet('One');
    sheet.mergeCells('B2:B2');
    assert.equal(sheet.hasMerges, true);
    assert.equal(sheet.getCell('B2').isMerged, false);
    assert.throws(() => sheet.mergeCells('A1:B2'), /already merged/);
    const data = streaming
      ? (await book.commit(), book.stream.read())
      : await book.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(data)['xl/worksheets/sheet1.xml']);
    assert.equal(xml.includes('<mergeCell ref="B2:B2"'), streaming);
    const copy = (await new Workbook().xlsx.load(data)).getWorksheet();
    assert.equal(copy.hasMerges, streaming);
    assert.equal(copy.rowCount, 2);
    assert.equal(copy.getRow(2).cellCount, streaming ? 2 : 0);
  }
});
