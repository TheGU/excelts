import { storedRow } from './sparse-handles.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, XlsxReadError } from '@thegu/excelts';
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

test('unMergeCells handles sparse ranges and does not restore replaced follower values', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'anchor';
  sheet.getCell('C3').value = 'follower';
  sheet.getCell('C3').style = { font: { italic: true } };
  sheet.mergeCellsWithoutStyle(['A1', 'XFD1048576']);
  assert.equal(sheet.getCell('C3').value, 'anchor');
  assert.equal(sheet.getCell('C3').font.italic, true);
  assert.equal(storedRow(sheet, 999999), undefined);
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
  sheet.mergeCells('C5:A3');
  assert.equal(sheet.getCell('C5').value, null);
  sheet.unMergeCells('A3');
  assert.equal(sheet.getCell('C5').value, null);
  sheet.mergeCells('XFD1048576:A6');
  assert.equal(storedRow(sheet, 500000), undefined);
  assert.throws(() => sheet.mergeCells('B7:A5'), /already merged/);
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

test('worksheet models reject malformed merge corners and XML reads only local ones', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const title = sheet.getCell('A3');
  title.value = 'kept';
  sheet.mergeCells('A3:C5');
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path]);
  for (const ref of ['C5:A0', 'XFE5:A3', 'C5:A3:B4', 'Data!A3:C5']) {
    assert.throws(() => {
      sheet.model = { ...sheet.model, merges: [ref] };
    }, RangeError);
    files[path] = strToU8(xml.replace('<mergeCell ref="A3:C5"', '<mergeCell ref="' + ref + '"'));
    // A file can hold text that is no local range, which the reader skips.
    if (/[!]|:.*:/.test(ref)) {
      const { worksheets } = await new Workbook().xlsx.load(zipSync(files));
      assert.deepEqual(worksheets[0].model.merges, []);
    } else await assert.rejects(book.xlsx.load(zipSync(files)), XlsxReadError);
    assert.equal(book.getWorksheet(), sheet);
    assert.equal(sheet.getCell('C5').master, title);
    assert.equal(title.value, 'kept');
  }
});

test('accessing a blank follower with axis defaults does not block a merge or a write', async () => {
  for (const readFirst of [true, false]) {
    const book = new Workbook();
    const sheet = book.addWorksheet();
    const row = sheet.getRow(1);
    const column = sheet.getColumn(2);
    row.font = { bold: true };
    column.font = { italic: true };
    column.numFmt = '0.00';
    column.alignment = { horizontal: 'right' };
    column.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFAABBCC' } };
    row.border = { bottom: { style: 'thin' } };
    row.protection = { hidden: true };
    const before = readFirst ? sheet.getCell('B1') : undefined;
    const master = sheet.getCell('A1');
    master.value = 'first';
    sheet.mergeCells('A1:B1');
    const follower = sheet.getCell('B1');
    if (before) assert.equal(follower, before);
    assert.equal(follower.style, master.style);
    follower.value = 'second';
    assert.equal(master.value, 'second');
    const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.equal(loaded.getWorksheet().getCell('B1').master.value, 'second');
    sheet.unMergeCells('B1');
    assert.equal(follower.value, null);
    assert.equal(follower.font, row.font);
    assert.equal(follower.border, row.border);
    assert.equal(follower.protection, row.protection);
    assert.equal(follower.fill, column.fill);
    assert.equal(follower.alignment, column.alignment);
    assert.equal(follower.numFmt, column.numFmt);
  }
});

test('a merge replaces follower values and styles and keeps their notes', () => {
  for (const [method, bold] of [
    ['mergeCells', true],
    ['mergeCellsWithoutStyle', undefined],
  ]) {
    const sheet = new Workbook().addWorksheet();
    sheet.getCell('A1').font = { bold: true };
    const last = sheet.getCell('C1');
    last.value = false;
    last.note = 'keep';
    sheet[method]('A1:C1');
    assert.equal(last.value, null);
    assert.equal(last.note, 'keep');
    assert.equal(last.font?.bold, bold);
    sheet.unMergeCells('A1');
    assert.deepEqual([last.value, last.font, last.note], [null, undefined, 'keep']);
  }
});

test('a rejected overlap leaves every value in place', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('C1:D1');
  sheet.getCell('A1').value = 'first';
  sheet.getCell('B1').value = 'second';
  assert.throws(() => sheet.mergeCells('A1:C1'), /already merged/);
  assert.equal(sheet.getCell('B1').value, 'second');
  assert.equal(sheet.getCell('B1').isMerged, false);
});

test('inherited formats on distant allocated followers keep huge merges sparse', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getColumn(16384).numFmt = '0.00';
  const last = sheet.getCell('XFD1048576');
  sheet.mergeCells('A1:XFD1048576');
  last.value = 42;
  assert.equal(sheet.getCell('A1').value, 42);
  assert.equal(storedRow(sheet, 500000), undefined);
  sheet.unMergeCells('A1');
  assert.equal(last.numFmt, '0.00');
  assert.equal(sheet.allocatedRows().length, 2);
  assert.equal(sheet.findRow(500000).cellCount, 16384);
  assert.equal(sheet.findRow(500000).allocatedCells().length, 0);
  assert.equal(sheet.allocatedRows().length, 3);
});

test('a font-only row does not override the column number format after a reload', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getRow(1).font = { bold: true };
  sheet.getColumn(2).numFmt = '0.000';
  sheet.mergeCells('A1:B1');
  sheet.getCell('B1').value = 'Title';
  const bytes = await book.xlsx.writeBuffer();
  const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  loaded.unMergeCells('B1');
  assert.equal(loaded.getRow(1).numFmt, undefined);
  assert.equal(loaded.getCell('B1').numFmt, '0.000');
  assert.equal(loaded.getCell('B1').font.bold, true);
  loaded.getCell('B1').value = 1.5;
  const again = await new Workbook().xlsx.load(await loaded.workbook.xlsx.writeBuffer());
  assert.equal(again.getWorksheet().getCell('B1').numFmt, '0.000');

  // An explicit reset to General on the row still overrides the column.
  const parts = unzipSync(bytes);
  const path = 'xl/styles.xml';
  const xml = strFromU8(parts[path]);
  const explicit = xml.replace(
    /<xf numFmtId="0" fontId="1"/,
    '<xf applyNumberFormat="1" numFmtId="0" fontId="1"',
  );
  assert.notEqual(explicit, xml);
  parts[path] = strToU8(explicit);
  const reset = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet();
  reset.unMergeCells('B1');
  assert.equal(reset.getCell('B1').numFmt, 'General');
});

test('explicit General on a row or cell is distinct from the implicit number format', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getColumn(2).numFmt = '0.00';
  sheet.getRow(1).numFmt = 'General';
  sheet.getRow(2).font = { italic: true };
  sheet.getCell('B3').numFmt = 'General';
  sheet.getCell('B3').value = 7;
  for (let i = 0; i < 2; i++) {
    await book.xlsx.load(await book.xlsx.writeBuffer());
    const loaded = book.getWorksheet();
    assert.equal(loaded.getRow(1).numFmt, 'General');
    assert.equal(loaded.getCell('B1').numFmt, 'General');
    assert.equal(loaded.getCell('B2').numFmt, '0.00');
    assert.equal(loaded.getCell('B3').numFmt, 'General');
  }
});
