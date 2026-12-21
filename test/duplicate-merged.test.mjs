import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';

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
    assert.equal(!!sheet.findRow(2), touchFollower);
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

test('duplicateRow rejects an insertion that splits a merge without changing the sheet', () => {
  const sheet = new Workbook().addWorksheet('Data');
  sheet.getCell('A1').value = 'top';
  sheet.getCell('A3').value = 'after';
  sheet.mergeCells('A1:B2');
  const before = {
    merges: [...sheet.model.merges],
    values: [sheet.getCell('A1').value, sheet.getCell('A3').value],
    rows: sheet.rowCount,
  };

  assert.throws(() => sheet.duplicateRow(1, 1, true));
  assert.deepEqual(sheet.model.merges, before.merges);
  assert.equal(sheet.getCell('A1').value, before.values[0]);
  assert.equal(sheet.getCell('A3').value, before.values[1]);
  assert.equal(sheet.rowCount, before.rows);
});

test('duplicateRow keeps direct links, references and grouped formulas protected', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('B1').merge(sheet.getCell('A1'));
  assert.throws(() => sheet.duplicateRow(1, 1), /linked/);
  sheet.getCell('B1').release();
  sheet.getCell('A1').addMergeRef();
  assert.throws(() => sheet.duplicateRow(1, 1), /linked/);
  sheet.getCell('A1').releaseMergeRef();
  sheet.fillFormula('A1:B1', 'C1');
  assert.throws(() => sheet.duplicateRow(1, 1), /grouped/);
  assert.equal(sheet.findRow(2), undefined);
});
