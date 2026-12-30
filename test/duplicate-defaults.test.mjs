import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

function fixture() {
  const sheet = new Workbook().addWorksheet('Rows');
  sheet.addRows([['One'], ['Two'], ['Three'], ['Four']]);
  sheet.getRow(1).height = 42;
  sheet.getCell('A1').font = { bold: true };
  return sheet;
}

test('duplicateRow defaults to one copy and overwrites the next row unless insertion is requested', async () => {
  for (const insert of [false, true]) {
    const sheet = fixture();
    if (insert) sheet.duplicateRow(1, undefined, true);
    else sheet.duplicateRow(1);
    const copy = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
    for (const current of [sheet, copy.getWorksheet()]) {
      assert.deepEqual(
        current.getColumn(1).values.slice(1),
        insert ? ['One', 'One', 'Two', 'Three', 'Four'] : ['One', 'One', 'Three', 'Four'],
      );
      assert.equal(current.getRow(2).height, 42);
      assert.equal(current.getCell('A2').font.bold, true);
    }
    assert.equal(sheet.getCell('A1').style, sheet.getCell('A2').style);
  }
});

test('omitted count uses the same merge edit and last-row check as an explicit single copy', () => {
  const sheet = fixture();
  sheet.mergeCells('A1:B1');
  sheet.duplicateRow(1);
  assert.equal(sheet.getCell('B2').value, 'One');
  assert.equal(sheet.getCell('B2').isMerged, false);
  // Overwriting the master's row leaves its value in the rest of the merge.
  for (const count of [undefined, 1]) {
    sheet.getCell('C2').value = 'kept';
    sheet.mergeCells('C2:C4');
    sheet.duplicateRow(1, count);
    assert.deepEqual(sheet.model.merges, ['A1:B1', 'C3:C4']);
    assert.equal(sheet.getCell('C2').value, null);
    assert.equal(sheet.getCell('C3').value, 'kept');
    sheet.unMergeCells('C3');
  }
  sheet.getCell('A1048575').value = 'last';
  sheet.duplicateRow(1048575);
  assert.throws(() => sheet.duplicateRow(1048576), RangeError);
  assert.equal(sheet.getCell('A1048576').value, 'last');
});

test('only undefined defaults the count, while zero remains a no-op', () => {
  const sheet = fixture();
  const original = sheet.getRow(2);
  sheet.duplicateRow(1, 0, true);
  for (const count of [null, false, '1', NaN, Infinity, -1, 1.5]) {
    assert.throws(() => sheet.duplicateRow(1, count), RangeError);
  }
  assert.equal(sheet.getRow(2), original);
  assert.equal(original.getCell(1).value, 'Two');
  assert.equal(sheet.rowCount, 4);
});
