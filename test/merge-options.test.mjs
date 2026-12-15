import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';

test('mergeCells accepts public range overloads', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const twoCorner = sheet.mergeCells('B2', 'C3');
  assert.equal(sheet.getCell('B2').isMerged, true);
  assert.equal(sheet.getCell('C3').master, sheet.getCell('B2'));
  assert.equal(twoCorner, undefined);

  sheet.unMergeCells('B2');
  sheet.mergeCells({ top: 4, left: 2, bottom: 5, right: 3 });
  assert.equal(sheet.getCell('B4').isMerged, true);
  sheet.unMergeCells('B4');

  sheet.mergeCells([6, 2, 7, 3]);
  assert.equal(sheet.getCell('B6').isMerged, true);
  sheet.unMergeCells('B6');

  const named = book.addWorksheet('Other');
  sheet.mergeCells('C8', 'D9', 'Other');
  assert.equal(named.getCell('C8').isMerged, false);
  assert.equal(sheet.getCell('C8').isMerged, true);
});

test('mergeCellsWithoutStyle keeps preexisting follower styles independent', () => {
  const sheet = new Workbook().addWorksheet();
  const anchor = sheet.getCell('A1');
  const follower = sheet.getCell('B1');
  anchor.style = { font: { bold: true } };
  follower.style = { font: { italic: true }, numFmt: '0.00' };

  sheet.mergeCellsWithoutStyle('A1:B1');
  assert.equal(follower.master, anchor);
  assert.deepEqual(anchor.font, { bold: true });
  assert.deepEqual(follower.font, { italic: true });
  assert.equal(follower.numFmt, '0.00');

  sheet.unMergeCells('B1');
  assert.equal(anchor.isMerged, false);
  assert.equal(follower.isMerged, false);
  assert.deepEqual(anchor.font, { bold: true });
  assert.equal(follower.font, undefined);
  assert.equal(follower.numFmt, undefined);
});

test('unMergeCells handles sparse ranges without discarding populated followers', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'anchor';
  sheet.getCell('C3').value = 'follower';
  sheet.getCell('C3').style = { font: { italic: true } };
  assert.throws(() => sheet.mergeCellsWithoutStyle('A1:C3'));
  assert.equal(sheet.getCell('C3').value, 'follower');
  assert.equal(sheet.getCell('A1').isMerged, false);
  sheet.getCell('C3').value = null;
  sheet.mergeCellsWithoutStyle(['A1', 'XFD1048576']);
  assert.equal(sheet.findRow(999999), undefined);
  assert.equal(sheet.getCell('XFD1048576').value, 'anchor');
  sheet.unMergeCells({ top: 3, bottom: 4, left: 1, right: 2 });
  assert.equal(sheet.getCell('C3').master, sheet.getCell('C3'));
  assert.equal(sheet.getCell('A1').value, 'anchor');
  assert.equal(sheet.getCell('C3').font, undefined);
});

test('independent merge formatting survives XLSX for existing and lazy followers', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.getCell('D1').font = { bold: true };
  sheet.getCell('E1').font = { italic: true };
  sheet.mergeCellsWithoutStyle(1, 4, 2, 5);
  sheet.getCell('E2').numFmt = '0.00';
  sheet.getCell('E1').value = 'merged';
  const loaded = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(loaded.getCell('D1').value, 'merged');
  assert.equal(loaded.getCell('E1').font.italic, true);
  assert.equal(loaded.getCell('D1').font.bold, true);
  assert.equal(loaded.getCell('E2').numFmt, '0.00');
  assert.equal(loaded.getCell('E2').master, loaded.getCell('D1'));
  loaded.unMergeCells([1, 4, 2, 5]);
  assert.equal(loaded.getCell('E2').numFmt, undefined);
  assert.equal(loaded.getCell('E2').value, null);
});
