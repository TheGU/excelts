import { storedRow } from './sparse-handles.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

test('duplicateRow copies a vertically merged source without moving its merge', () => {
  for (const touchFollower of [false, true]) {
    const sheet = new Workbook().addWorksheet('Data');
    sheet.getCell('A1').value = 'master';
    sheet.getCell('A1').font = { italic: true };
    sheet.mergeCells('A1:B2');
    if (touchFollower) sheet.getCell('B2');

    sheet.duplicateRow(2, 1, true);

    assert.deepEqual(sheet.model.merges, ['A1:B2']);
    assert.equal(sheet.getCell('A3').value, 'master');
    assert.equal(sheet.getCell('B3').value, 'master');
    assert.equal(sheet.getCell('B3').font.italic, true);
    assert.equal(sheet.getCell('B3').isMerged, false);
    assert.equal(!!storedRow(sheet, 2), touchFollower);
    sheet.getCell('B3').value = 'edited';
    assert.equal(sheet.getCell('A1').value, 'master');
    assert.equal(sheet.getCell('A3').value, 'master');
  }
});

test('duplicateRow copies horizontal merged values and formatting in insert and overwrite modes', () => {
  for (const insert of [true, false]) {
    const sheet = new Workbook().addWorksheet('Data');
    sheet.getCell('A1').value = 'label';
    sheet.getCell('A1').font = { italic: true };
    sheet.mergeCells('A1:C1');
    sheet.getCell('A2').value = 'replaced';

    sheet.duplicateRow(1, 1, insert);

    assert.deepEqual(sheet.model.merges, ['A1:C1']);
    assert.equal(sheet.getCell('A2').value, 'label');
    assert.equal(sheet.getCell('B2').value, 'label');
    assert.equal(sheet.getCell('C2').value, 'label');
    assert.equal(sheet.getCell('A2').font.italic, true);
    assert.equal(sheet.getCell('C2').font.italic, true);
    assert.equal(sheet.findCell('A3')?.value, insert ? 'replaced' : undefined);
  }
});

test('duplicateRow copies a blank styled merge master and omits its note', () => {
  const sheet = new Workbook().addWorksheet('Data');
  sheet.getCell('A1').font = { color: { argb: 'FFFF0000' } };
  sheet.getCell('A1').note = 'master note';
  sheet.getCell('B1').font = { italic: true };
  sheet.mergeCellsWithoutStyle('A1:B1');

  sheet.duplicateRow(1, 1, true);

  assert.deepEqual(sheet.model.merges, ['A1:B1']);
  assert.equal(sheet.getCell('A2').value, null);
  assert.equal(sheet.getCell('B2').value, null);
  assert.equal(sheet.getCell('A2').font.color.argb, 'FFFF0000');
  assert.equal(sheet.getCell('A2').note, undefined);
  assert.equal(sheet.getCell('B2').font.italic, true);
});

test('duplicateRow grows a merge that continues below the inserted copies', () => {
  const sheet = new Workbook().addWorksheet('Data');
  sheet.getCell('A1').value = 'top';
  sheet.getCell('A3').value = 'after';
  sheet.mergeCells('A1:B2');
  sheet.getCell('C1').value = 'beside';
  sheet.getCell('C2').value = 'last';

  sheet.duplicateRow(1, 2, true);
  assert.deepEqual(sheet.model.merges, ['A1:B4']);
  assert.equal(sheet.getCell('B3').master, sheet.getCell('A1'));
  assert.equal(sheet.getCell('A1').value, 'top');
  assert.deepEqual(sheet.getColumn(3).values.slice(1), ['beside', 'beside', 'beside', 'last']);
  assert.equal(sheet.getCell('A5').value, 'after');
});

test('duplicateRow protects manual references and copies the first row of a taller formula group', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').addMergeRef();
  assert.throws(() => sheet.duplicateRow(1, 1), /reference/);
  sheet.getCell('A1').releaseMergeRef();
  sheet.fillFormula('A1:B2', 'C1');
  sheet.duplicateRow(1, 1);
  assert.equal(sheet.getCell('A1').value.ref, 'A1:B2');
  assert.equal(sheet.getCell('A2').value.sharedFormula, 'A1');
  assert.equal(sheet.getCell('B2').value.sharedFormula, 'A1');
  assert.equal(sheet.getCell('B2').formula, 'D2');
});

test('duplicateRow shares row and cell formatting until a whole style is replaced', async () => {
  for (const insert of [false, true]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Data');
    const source = sheet.addRow([1, 'original']);
    source.style = { font: { size: 11 } };
    const cell = source.getCell(1);
    cell.font = { size: 12 };
    cell.numFmt = '0%';
    cell.note = 'keep only the original';
    source.getCell(5).font = { italic: true };
    sheet.duplicateRow(1, 2, insert);
    const first = sheet.getRow(2);
    const last = sheet.getRow(3);
    assert.equal(first.style, source.style);
    assert.equal(last.style, source.style);
    assert.equal(first.getCell(1).style, cell.style);
    assert.equal(last.getCell(1).style, cell.style);
    assert.equal(first.getCell(5).style, source.getCell(5).style);
    assert.equal(first.findCell(4), undefined);
    assert.equal(first.getCell(1).note, undefined);
    first.style.font.size = 14;
    first.getCell(1).font.size = 16;
    last.getCell(1).style.numFmt = '0.00';
    assert.equal(source.font.size, 14);
    assert.equal(cell.font.size, 16);
    assert.equal(cell.numFmt, '0.00');
    // A setter changes its own cell or row alone.
    last.getCell(5).numFmt = '0.000';
    last.font = { size: 30 };
    assert.equal(cell.font.size, 16);
    assert.equal(source.getCell(5).numFmt, undefined);
    assert.equal(first.getCell(5).numFmt, undefined);
    assert.equal(source.font.size, 14);
    last.style = { font: { size: 20 } };
    last.getCell(1).style = { font: { size: 21 } };
    last.getCell(1).value = 2;
    assert.equal(cell.value, 1);
    assert.equal(cell.font.size, 16);
    assert.equal(first.font.size, 14);
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(copy.getCell('A1').font.size, 16);
    assert.equal(copy.getCell('A2').numFmt, '0.00');
    assert.equal(copy.getCell('A3').font.size, 21);
    assert.equal(copy.getCell('A3').value, 2);
  }
});

test('duplicateRow shares the original merge style with copies of implicit followers', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('B1').value = 'one';
  sheet.mergeCells('B1:D2');
  sheet.getCell('B1').font = { size: 12 };
  sheet.duplicateRow(2, 2, true);
  assert.equal(storedRow(sheet, 2), undefined);
  assert.equal(sheet.getCell('B3').style, sheet.getCell('B1').style);
  assert.equal(sheet.getCell('D4').style, sheet.getCell('B1').style);
  sheet.getCell('D4').font.size = 14;
  assert.equal(sheet.getCell('C2').font.size, 14);
  sheet.getCell('C3').value = 'independent';
  assert.equal(sheet.getCell('B1').value, 'one');
});

test('duplicateRow validates live styles before shifting rows and names', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.addRow(['first']);
  const tail = sheet.addRow(['next']);
  book.definedNames.add('Data!A2', 'Tail');
  sheet.getCell('A1').font = { size: 12 };
  sheet.getCell('A1').font.size = -2;
  assert.throws(() => sheet.duplicateRow(1, 2, true));
  assert.equal(sheet.getRow(2), tail);
  assert.deepEqual(book.definedNames.getRanges('Tail').ranges, ['Data!$A$2']);
});

test('insertion and append with inherited styles still produce independent copies', () => {
  for (const action of ['insert', 'add']) {
    const sheet = new Workbook().addWorksheet();
    const source = sheet.addRow([1]);
    source.font = { size: 12 };
    const next = action === 'insert' ? sheet.insertRow(2, [2], 'i') : sheet.addRow([2], 'i');
    assert.notEqual(next.style, source.style);
    assert.notEqual(next.getCell(1).style, source.getCell(1).style);
    next.getCell(1).font.size = 14;
    assert.equal(source.getCell(1).font.size, 12);
  }
});
