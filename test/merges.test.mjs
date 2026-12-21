import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';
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
test('merge validation preserves populated cells and avoids allocating the entire rectangle', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('B2').value = 0;
  assert.throws(() => sheet.mergeCells('A1:B2'));
  assert.equal(sheet.getCell('B2').value, 0);
  sheet.mergeCells(3, 1, 1048576, 16384);
  assert.equal(sheet.findRow(500000), undefined);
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
  assert.equal(sheet.findRow(500000), undefined);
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
  assert.equal(sheet.findRow(5), undefined);
  assert.equal(sheet.findCell('D2'), undefined);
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
  assert.equal(sheet.findCell('B1'), undefined);
  assert.equal(sheet.findRow(1048576), undefined);
  sheet.unMergeCells('A1');
  sheet.mergeCells('XFD1:XFD1048576');
  assert.equal(sheet.actualRowCount, 1048575);
  assert.equal(sheet.actualColumnCount, 1);
  assert.equal(sheet.columnCount, 16384);
  assert.equal(sheet.getRow(1).hasValues, false);
  assert.equal(sheet.findRow(1048576), undefined);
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
  const { stream } = await import('excelts');
  for (const streaming of [false, true]) {
    const book = streaming ? new stream.xlsx.WorkbookWriter() : new Workbook();
    const sheet = book.addWorksheet('One');
    sheet.mergeCells('B2:B2');
    assert.equal(sheet.hasMerges, true);
    assert.equal(sheet.getCell('B2').isMerged, false);
    assert.throws(() => sheet.mergeCells('A1:B2'), /overlap/i);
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
