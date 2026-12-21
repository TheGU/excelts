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
