import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

for (const insert of [true, false]) {
  test(
    'duplicateRow snapshots linked values without copying the link, insert=' + insert,
    async () => {
      const book = new Workbook(),
        sheet = book.addWorksheet();
      const master = sheet.getCell('C3'),
        linked = sheet.getCell('E3'),
        independent = sheet.getCell('H3');
      master.value = { text: 'Report', hyperlink: 'https://example.org' };
      master.font = { bold: true };
      linked.merge(master);
      independent.font = { italic: true };
      independent.merge(master, true);
      linked.note = 'source';
      sheet.getCell('A4').value = 'marker';
      sheet.duplicateRow(3, 2, insert);
      assert.equal(sheet.getCell('A6').value, insert ? 'marker' : null);
      for (const row of [4, 5]) {
        assert.equal(sheet.findCell('D' + row), undefined);
        for (const col of ['C', 'E', 'H']) {
          const cell = sheet.getCell(col + row);
          assert.equal(cell.master, cell);
          assert.equal(cell.isMerged, false);
          assert.equal(cell.note, undefined);
          assert.equal(cell.style, sheet.getCell(col + '3').style);
          assert.deepEqual(cell.value, master.value);
        }
      }
      sheet.getCell('E4').value = { ...sheet.getCell('E4').value, text: 'copy' };
      assert.equal(master.value.text, 'Report');
      assert.equal(sheet.getCell('E5').value.text, 'Report');
      assert.equal(sheet.getCell('C4').value.text, 'Report');
      const clone = new Workbook();
      clone.model = book.model;
      assert.equal(clone.getWorksheet().getCell('E3').master.address, 'C3');
      assert.equal(clone.getWorksheet().getCell('E4').master.address, 'E4');
      linked.release();
      assert.equal(master.isMerged, true);
      independent.unmerge();
      assert.equal(master.isMerged, false);
      assert.equal(sheet.getCell('H4').font.italic, true);
      assert.equal(sheet.getCell('H4').value.text, 'Report');
      const loaded = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
      assert.equal(loaded.getCell('E4').value.text, 'copy');
      assert.equal(loaded.getCell('H5').value.text, 'Report');
    },
  );
}

test('a direct link to a different row copies only the linked cell and its style', () => {
  const sheet = new Workbook().addWorksheet();
  const master = sheet.getCell('C2');
  master.value = false;
  sheet.getCell('F3').merge(master);
  sheet.getCell('G3').merge(sheet.getCell('D2'));
  sheet.duplicateRow(3, 1, true);
  assert.equal(sheet.findCell('C4'), undefined);
  assert.equal(sheet.getCell('F4').value, false);
  assert.equal(sheet.getCell('G4').value, null);
  assert.equal(sheet.getCell('G4').isMerged, false);
  master.value = 123;
  assert.equal(sheet.getCell('F3').value, 123);
  assert.equal(sheet.getCell('F4').value, false);
});

test('duplicating a row cannot move or overwrite either endpoint of a direct link', () => {
  for (const insert of [true, false])
    for (const reverse of [true, false]) {
      const sheet = new Workbook().addWorksheet();
      const master = sheet.getCell(reverse ? 'C4' : 'C3');
      const follower = sheet.getCell(reverse ? 'E3' : 'E4');
      master.value = 0;
      follower.merge(master);
      const marker = sheet.getCell('A4');
      marker.value = 'keep';
      assert.throws(() => sheet.duplicateRow(3, 1, insert), /linked/);
      assert.equal(sheet.getCell('A4'), marker);
      assert.equal(sheet.getCell(follower.address).master, master);
      assert.equal(follower.value, 0);
      assert.equal(sheet.rowCount, 4);
    }
});

test('a later direct link survives a shorter overwrite but prevents insertion', () => {
  const sheet = new Workbook().addWorksheet();
  const master = sheet.getCell('A3'),
    follower = sheet.getCell('D8');
  master.value = 'value';
  follower.merge(master);
  assert.throws(() => sheet.duplicateRow(3, 2, true), /linked/);
  sheet.duplicateRow(3, 2, false);
  assert.equal(sheet.getCell('A5').isMerged, false);
  assert.equal(sheet.getCell('A5').value, 'value');
  assert.equal(sheet.getCell('D8').master, master);
});

test('manual references on either linked endpoint protect the source until released', () => {
  const sheet = new Workbook().addWorksheet();
  const master = sheet.getCell('B1'),
    follower = sheet.getCell('D1');
  follower.merge(master);
  for (const cell of [master, follower]) {
    cell.addMergeRef();
    assert.throws(() => sheet.duplicateRow(1, 1, true), /reference/);
    assert.equal(sheet.findRow(2), undefined);
    cell.releaseMergeRef();
  }
  sheet.duplicateRow(1, 1, true);
  assert.equal(sheet.getCell('D2').isMerged, false);
});

test('a copy of a cell linked to a formula group master shows the same ordinary formula', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.fillFormula('A3:C3', 'A1+1', [2, 3, 4]);
  const master = sheet.getCell('A3');
  sheet.getCell('F3').merge(master);
  sheet.duplicateRow(3, 1, true);
  assert.equal(sheet.getCell('F3').master, master);
  assert.equal(master.value.ref, 'A3:C3');
  assert.equal(sheet.getCell('A4').value.ref, 'A4:C4');
  assert.equal(sheet.getCell('A4').formula, 'A1+1');
  assert.deepEqual(sheet.getCell('F4').value, { formula: 'A1+1', result: 2 });
});

test('streaming copies retain ordinary formulas and styled blanks after commit', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = writer.addWorksheet();
  sheet.getCell('B3').value = { formula: '1-1', result: 0 };
  sheet.getCell('E3').merge(sheet.getCell('B3'));
  sheet.getCell('G3').font = { bold: true };
  sheet.getCell('G3').merge(sheet.getCell('A2'), true);
  sheet.duplicateRow(3, 2, true);
  await writer.commit();
  const saved = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.deepEqual(saved.getCell('E4').value, { formula: '1-1', result: 0 });
  assert.equal(saved.getCell('G5').font.bold, true);
  assert.equal(saved.hasMerges, false);
});
