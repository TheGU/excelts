import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, XlsxReadError } from 'excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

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

test('worksheet merges normalize reversed corners and keep qualified addresses on the receiver', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const other = book.addWorksheet("O'Brien");
  const master = sheet.getCell('A3');
  master.value = 'Title';
  for (const args of [
    ['C5:A3'],
    ['C3:A5'],
    ['$A$5:$C$3'],
    ['C5', 'A3'],
    [['C5', 'A3']],
    [5, 3, 3, 1],
    [[5, 3, 3, 1]],
    [5, 3, 3, 1, "O'Brien"],
    ["'O''Brien'!C5:A3"],
    [['C3', 'A5', "O'Brien"]],
    [[5, 3, 3, 1, "O'Brien"]],
  ]) {
    sheet.mergeCells(...args);
    assert.equal(sheet.getCell('C5').master, master);
    assert.deepEqual(sheet.model.merges, ['A3:C5']);
    assert.equal(other.rowCount, 0);
    sheet.unMergeCells(...args);
    assert.equal(sheet.hasMerges, false);
  }
  sheet.getCell('C5').font = { italic: true };
  sheet.mergeCellsWithoutStyle('C3:A5');
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('C5').master.address, 'A3');
  assert.equal(copy.getCell('C5').value, 'Title');
  assert.equal(copy.getCell('C5').font.italic, true);
});

test('reversed merges enforce overlap, content and bounds checks without expanding sparse ranges', () => {
  const sheet = new Workbook().addWorksheet('Data');
  sheet.getCell('C5').value = 'keep';
  assert.throws(() => sheet.mergeCells('C5:A3'), /discard/i);
  assert.equal(sheet.getCell('C5').value, 'keep');
  assert.equal(sheet.findRow(3), undefined);
  sheet.mergeCells('XFD1048576:A6');
  assert.equal(sheet.findRow(500000), undefined);
  assert.throws(() => sheet.mergeCells('B7:A5'), /overlap/i);
  for (const args of [
    ['XFE7:A5'],
    ['XFD1048577:A5'],
    ['C5:A3:A1'],
    ["'bad!A1:C5"],
    ['Other!C5', 'Data!A3'],
    [{ top: 5, left: 3, bottom: 3, right: 1 }],
  ])
    assert.throws(() => sheet.unMergeCells(...args), RangeError);
  assert.equal(sheet.getCell('XFD1048576').master.address, 'A6');
  sheet.unMergeCells([1048576, 16384, 6, 1]);
  assert.equal(sheet.hasMerges, false);
});

test('worksheet model and XML ranges remain ordered and local after public merge normalization', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const title = sheet.getCell('A3');
  title.value = 'kept';
  sheet.mergeCells('A3:C5');
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path]);
  for (const ref of ['C5:A3', 'Data!A3:C5']) {
    assert.throws(() => {
      sheet.model = { ...sheet.model, merges: [ref] };
    }, RangeError);
    files[path] = strToU8(xml.replace('<mergeCell ref="A3:C5"', '<mergeCell ref="' + ref + '"'));
    await assert.rejects(book.xlsx.load(zipSync(files)), XlsxReadError);
    assert.equal(book.getWorksheet(), sheet);
    assert.equal(sheet.getCell('C5').master, title);
    assert.equal(title.value, 'kept');
  }
});
