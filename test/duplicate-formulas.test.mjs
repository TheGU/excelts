import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from 'excelts';

function source(sheet) {
  sheet.fillFormula('C3:E3', 'A1+$B$1', [0, false, 4]);
  sheet.fillFormula('G3:I3', 'A1:C1*2', [0, 2, 4], 'array');
  sheet.getCell('D3').font = { bold: true };
  sheet.getCell('G3').note = 'Master';
  sheet.getRow(3).height = 31;
  sheet.getCell('E3').name = 'Original';
  sheet.getCell('A4').value = 'after';
}

function check(sheet) {
  for (const n of [3, 4, 5]) {
    assert.equal(sheet.getRow(n).height, 31);
    assert.equal(sheet.getCell('D' + n).font.bold, true);
    assert.deepEqual(sheet.getCell('C' + n).value, {
      formula: 'A1+$B$1',
      shareType: 'shared',
      ref: 'C' + n + ':E' + n,
      result: 0,
    });
    assert.deepEqual(sheet.getCell('D' + n).value, { sharedFormula: 'C' + n, result: false });
    assert.equal(sheet.getCell('E' + n).formula, 'C1+$B$1');
    assert.equal(sheet.getCell('E' + n).result, 4);
    assert.deepEqual(sheet.getCell('G' + n).value, {
      formula: 'A1:C1*2',
      shareType: 'array',
      ref: 'G' + n + ':I' + n,
      result: 0,
    });
    assert.equal(sheet.getCell('H' + n).value, 2);
    assert.equal(sheet.getCell('I' + n).value, 4);
    assert.equal(sheet.getCell('G' + n).note, n === 3 ? 'Master' : undefined);
    assert.deepEqual(sheet.getCell('E' + n).names, n === 3 ? ['Original'] : []);
  }
}
for (const insert of [false, true]) {
  test(
    'duplicateRow gives each horizontal group its own bounds with insert=' + insert,
    async () => {
      const book = new Workbook(),
        sheet = book.addWorksheet('Report');
      source(sheet);
      sheet.duplicateRow(3, 2, insert);
      check(sheet);
      assert.equal(sheet.getCell('D3').style, sheet.getCell('D5').style);
      assert.equal(sheet.findCell('F4'), undefined);
      assert.equal(sheet.getCell('A6').value, insert ? 'after' : null);
      const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
      check(copy.getWorksheet());
      sheet.getCell('C3').value = { formula: 'B2', shareType: 'shared', ref: 'C3:E3' };
      assert.equal(sheet.getCell('D3').formula, 'C2');
      assert.equal(sheet.getCell('D4').formula, 'B1+$B$1');
    },
  );
}

test('copies of manually linked sparse cells refer to the new ordinary master', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.getCell('B2').value = { formula: 'A1', result: 1 };
  sheet.getCell('H2').value = { sharedFormula: 'B2', result: { error: '#N/A' }, date1904: true };
  sheet.duplicateRow(2, 1, true);
  assert.equal(sheet.findCell('D3'), undefined);
  assert.deepEqual(sheet.getCell('B3').value, { formula: 'A1', result: 1 });
  assert.deepEqual(sheet.getCell('H3').value, {
    sharedFormula: 'B3',
    result: { error: '#N/A' },
    date1904: true,
  });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('B3').value.ref, 'B3:H3');
  assert.equal(copy.getWorksheet().getCell('H3').value.sharedFormula, 'B3');
});

test('malformed or cross-row formula links cannot be copied over existing cells', () => {
  for (const value of [
    { sharedFormula: 'A1' },
    { sharedFormula: 'A2' },
    { sharedFormula: 'F2' },
    { sharedFormula: 'E2' },
    { formula: '1', ref: 'E2:F3', shareType: 'array' },
    { formula: '1', ref: 'D2:E2', shareType: 'shared' },
  ]) {
    const sheet = new Workbook().addWorksheet();
    sheet.getCell('A1').value = { formula: '1' };
    sheet.getCell('A2').value = { formula: '1', shareType: 'shared', ref: 'A2:B2' };
    sheet.getCell('F2').value = { formula: '1' };
    sheet.getCell('E2').value = value;
    const marker = sheet.getCell('D3');
    marker.value = 'keep';
    assert.throws(() => sheet.duplicateRow(2, 1, false), /formula|grouped/i);
    assert.equal(sheet.getCell('D3'), marker);
    assert.equal(marker.value, 'keep');
  }
});

test('a valid grouped row cannot overwrite only part of an existing array', () => {
  const sheet = new Workbook().addWorksheet();
  source(sheet);
  sheet.fillFormula('F4:G5', 'A1*2', [1, 2, 3, 4], 'array');
  assert.throws(() => sheet.duplicateRow(3, 1, false), /formula group/i);
  assert.equal(sheet.getCell('F4').value.ref, 'F4:G5');
  assert.equal(sheet.getCell('A4').value, 'after');
  assert.equal(sheet.getCell('E3').name, 'Original');
});

test('streaming copies preserve group ids and styles before commit', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = writer.addWorksheet('Report');
  source(sheet);
  sheet.duplicateRow(3, 2, true);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  check(copy.getWorksheet());
});
