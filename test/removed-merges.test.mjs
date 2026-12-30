import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

function fixture() {
  const sheet = new Workbook().addWorksheet('Data');
  sheet.getCell('C3').value = 'old';
  sheet.mergeCells('C3:D4');
  sheet.getCell('E5').value = 'next';
  sheet.mergeCells('E5:F6');
  return sheet;
}

for (const [axis, destination, last] of [
  ['Rows', 'E3', 'F4'],
  ['Columns', 'C5', 'D6'],
]) {
  test('splice' + axis + ' removes a whole merge and moves the next one', async () => {
    const sheet = fixture();
    sheet.getCell('D4');
    sheet.getCell('F6');
    sheet['splice' + axis](3, 2);
    const copy = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
    for (const current of [sheet, copy.getWorksheet()]) {
      assert.deepEqual(current.model.merges, [destination + ':' + last]);
      assert.equal(current.getCell('C3').isMerged, false);
      assert.equal(current.getCell('C3').value, null);
      assert.equal(current.getCell(last).master, current.getCell(destination));
      assert.equal(current.getCell(last).value, 'next');
    }
  });

  test('splice' + axis + ' with equal counts removes only the covered merge', () => {
    const sheet = fixture();
    const kept = sheet.getCell('F6');
    const master = kept.master;
    sheet['splice' + axis](3, 2, [null, null, 1, 2], [null, null, 3, 4]);
    assert.deepEqual(sheet.model.merges, ['E5:F6']);
    assert.equal(sheet.getCell('C3').value, 1);
    assert.equal(sheet.getCell('D4').value, 4);
    assert.equal(sheet.getCell('F6'), kept);
    assert.equal(kept.master, master);
    assert.equal(master.value, 'next');
  });

  test(
    'splice' + axis + ' rolls back a covered merge on invalid input and cuts a later one',
    () => {
      const sheet = fixture();
      const original = sheet.getCell('C3');
      const follower = sheet.getCell('D4');
      assert.throws(() => sheet['splice' + axis](3, 2, [NaN]), TypeError);
      assert.deepEqual(sheet.model.merges, ['C3:D4', 'E5:F6']);
      assert.equal(sheet.getCell('C3'), original);
      assert.equal(sheet.getCell('D4'), follower);
      assert.equal(follower.master, original);
      assert.equal(follower.value, 'old');
      sheet['splice' + axis](3, 3);
      assert.deepEqual(sheet.model.merges, [axis === 'Rows' ? 'E3:F3' : 'C5:C6']);
      assert.equal(sheet.getCell(axis === 'Rows' ? 'F3' : 'C6').value, 'next');
    },
  );
}

test('row-local removal covers one horizontal merge and preserves unrelated rows', () => {
  const sheet = fixture();
  const row = sheet.getRow(8);
  sheet.mergeCells('C8:D8');
  sheet.mergeCells('E8:F8');
  row.getCell('E').value = 'moved';
  row.splice(3, 2, 'replacement');
  assert.equal(row.getCell('C').value, 'replacement');
  assert.equal(row.getCell('E').master.address, 'D8');
  assert.equal(row.getCell('E').value, 'moved');
  assert.deepEqual(sheet.model.merges, ['C3:D4', 'E5:F6', 'D8:E8']);
  assert.throws(() => sheet.getRow(3).splice(3, 2), /merge/i);
  assert.equal(sheet.getCell('D4').value, 'old');
});

test('removing a full-height merge clears its sparse row extent', () => {
  const sheet = new Workbook().addWorksheet('Sparse');
  sheet.mergeCells('C1:D1048576');
  assert.equal(sheet.rowCount, 1048576);
  sheet.spliceColumns(2, 4);
  assert.equal(sheet.hasMerges, false);
  assert.equal(sheet.rowCount, 1);
  assert.equal(sheet.findRow(500000), undefined);
  assert.equal(sheet.addRow(['after']).number, 2);
});

test('deletion can shift an intact merge onto the exact vacated rectangle', () => {
  const sheet = fixture();
  sheet.getCell('D4');
  sheet.spliceRows(3, 2);
  sheet.spliceColumns(3, 2);
  assert.deepEqual(sheet.model.merges, ['C3:D4']);
  assert.equal(sheet.getCell('D4').master, sheet.getCell('C3'));
  assert.equal(sheet.getCell('D4').value, 'next');
});

test('overwriting all rows of a merge with duplicates creates independent cells', () => {
  const sheet = fixture();
  sheet.getCell('C2').value = 'copied';
  sheet.duplicateRow(2, 2);
  assert.deepEqual(sheet.model.merges, ['E5:F6']);
  sheet.getCell('C3').value = 'edited';
  assert.equal(sheet.getCell('C4').value, 'copied');
  assert.equal(sheet.getCell('C2').value, 'copied');
});

test('an uncommitted streaming sheet removes a covered rectangle before export', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Stream');
  sheet.mergeCells('C3:D4');
  sheet.getCell('C3').value = 'removed';
  sheet.getCell('E5').value = 'retained';
  sheet.spliceRows(3, 2);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet().hasMerges, false);
  assert.equal(copy.getWorksheet().getCell('E3').value, 'retained');
});
