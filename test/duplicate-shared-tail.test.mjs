import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

function fill(sheet) {
  sheet.fillFormula('C3:E4', 'A1+$B$2', [1, 2, 3, 0, false, 6]);
  sheet.getRow(4).height = 26;
  sheet.getCell('E4').font = { bold: true };
  sheet.getCell('A5').value = 'after';
}

function check(sheet, insert) {
  assert.equal(sheet.getCell('C3').value.ref, 'C3:E6');
  assert.equal(sheet.getCell('C3').formula, 'A1+$B$2');
  assert.equal(sheet.getCell('D3').formula, 'B1+$B$2');
  assert.equal(sheet.getCell('A7').value, insert ? 'after' : null);
  for (const row of [4, 5, 6]) {
    assert.equal(sheet.getCell('A' + row).value, null);
    assert.equal(sheet.getRow(row).height, 26);
    assert.equal(sheet.getCell('E' + row).font.bold, true);
    assert.deepEqual(sheet.getCell('C' + row).value, { sharedFormula: 'C3', result: 0 });
    assert.deepEqual(sheet.getCell('D' + row).value, { sharedFormula: 'C3', result: false });
    assert.deepEqual(sheet.getCell('E' + row).value, { sharedFormula: 'C3', result: 6 });
    assert.equal(sheet.getCell('D' + row).formula, 'B' + (row - 2) + '+$B$2');
  }
}

for (const insert of [true, false]) {
  test('copying the bottom row extends the original shared group, insert=' + insert, async () => {
    const book = new Workbook(),
      sheet = book.addWorksheet();
    fill(sheet);
    const master = sheet.getCell('C3');
    sheet.duplicateRow(4, 2, insert);
    assert.equal(sheet.getCell('C3'), master);
    assert.equal(sheet.getCell('E4').style, sheet.getCell('E6').style);
    check(sheet, insert);
    check((await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet(), insert);
    sheet.duplicateRow(6, 1, true);
    assert.equal(master.value.ref, 'C3:E7');
    assert.equal(sheet.getCell('E7').formula, 'C5+$B$2');
    sheet.spliceRows(6, 1);
    assert.equal(master.value.ref, 'C3:E6');
    assert.equal(sheet.getCell('E6').formula, 'C4+$B$2');
  });

  test(
    'a manual link to an earlier row keeps its master and infers bounds on save, insert=' + insert,
    async () => {
      const book = new Workbook(),
        sheet = book.addWorksheet();
      sheet.getCell('A1').value = { formula: 'B1+1' };
      sheet.getCell('E2').value = { sharedFormula: 'A1', result: 4 };
      sheet.duplicateRow(2, 2, insert);
      assert.equal(sheet.getCell('A1').value.ref, undefined);
      assert.equal(sheet.findCell('A4'), undefined);
      assert.equal(sheet.getCell('E4').formula, 'F4+1');
      assert.deepEqual(sheet.getCell('E4').value, { sharedFormula: 'A1', result: 4 });
      const loaded = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
      assert.equal(loaded.getCell('A1').value.ref, 'A1:E4');
      assert.equal(loaded.getCell('E4').value.sharedFormula, 'A1');
      assert.equal(sheet.getCell('A1').value.ref, undefined);
    },
  );
}

test('sparse shared groups grow beside independent horizontal groups and keep live error results', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const error = { error: '#N/A' };
  sheet.getCell('A1').value = {
    formula: 'H1',
    result: error,
    date1904: true,
    shareType: 'shared',
    ref: 'A1:D3',
  };
  sheet.getCell('D3').value = { sharedFormula: 'A1', result: 9 };
  sheet.fillFormula('G2:G3', '2+2', [4, 4]);
  sheet.fillFormula('I3:J3', 'A1+1', [2, 3]);
  sheet.fillFormula('L3:M3', 'A1:B1*2', [2, 4], 'array');
  sheet.duplicateRow(3, 2, true);
  assert.equal(sheet.getCell('A1').result, error);
  assert.equal(sheet.getCell('A1').value.date1904, true);
  assert.equal(sheet.getCell('A1').value.ref, 'A1:D5');
  assert.equal(sheet.findCell('A5'), undefined);
  error.error = '#REF!';
  for (const s of [
    sheet,
    (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet(),
  ]) {
    assert.equal(s.getCell('A1').result.error, '#REF!');
    assert.equal(s.getCell('D5').formula, 'K5');
    assert.equal(s.getCell('G2').value.ref, 'G2:G5');
    assert.equal(s.getCell('G5').value.sharedFormula, 'G2');
    assert.equal(s.getCell('I5').value.ref, 'I5:J5');
    assert.equal(s.getCell('J5').value.sharedFormula, 'I5');
    assert.equal(s.getCell('L5').value.ref, 'L5:M5');
  }
});

test('reject invalid shared ranges before overwriting a marker', () => {
  for (const ref of ['B1:D3', 'C1:D2', 'C1:C3', 'B1:D4']) {
    const sheet = new Workbook().addWorksheet();
    sheet.getCell('C1').value = { formula: '1', shareType: 'shared', ref };
    sheet.getCell('D3').value = { sharedFormula: 'C1', result: 1 };
    sheet.getCell('A4').value = 'stay';
    assert.throws(() => sheet.duplicateRow(3, 1, false), /formula|grouped/i);
    assert.equal(sheet.getCell('C1').value.ref, ref);
    assert.equal(sheet.getCell('A4').value, 'stay');
  }
});

test('copying a middle row keeps the lower followers of the shared group', () => {
  for (const insert of [true, false]) {
    const sheet = new Workbook().addWorksheet();
    sheet.fillFormula('C1:D4', 'A1*2', [1, 2, 3, 4, 5, 6, 7, 8]);
    sheet.duplicateRow(3, 1, insert);
    const last = insert ? 5 : 4;
    assert.equal(sheet.getCell('C1').value.ref, 'C1:D' + last);
    assert.deepEqual(sheet.getCell('D4').value, { sharedFormula: 'C1', result: 6 });
    assert.equal(sheet.getCell('D4').formula, 'B4*2');
    assert.equal(sheet.getCell('D' + last).formula, `B${last}*2`);
    assert.equal(sheet.getCell('D' + last).result, insert ? 8 : 6);
  }
});

test('later grid, style and name failures leave every shared master unchanged', () => {
  for (const failure of ['array', 'style', 'name', 'link']) {
    const book = new Workbook(),
      sheet = book.addWorksheet('Grid');
    fill(sheet);
    sheet.fillFormula('G2:H4', '2+2');
    const marker = sheet.getCell('A5');
    if (failure === 'array') sheet.fillFormula('J4:J5', '1+1', [2, 2], 'array');
    if (failure === 'name') book.definedNames.add('Grid!A1048576', 'Limit');
    if (failure === 'style') {
      marker.font = { size: 13 };
      marker.font.size = -2;
    }
    if (failure === 'link') sheet.getCell('K4').value = { sharedFormula: 'J1' };
    assert.throws(() => sheet.duplicateRow(4, 2, true));
    assert.equal(sheet.getCell('C3').value.ref, 'C3:E4');
    assert.equal(sheet.getCell('G2').value.ref, 'G2:H4');
    assert.equal(sheet.getCell('A5'), marker);
    assert.equal(sheet.findRow(6), undefined);
  }
});

test('a streaming writer emits the extended declared group before releasing the master', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true }),
    sheet = writer.addWorksheet('Report');
  fill(sheet);
  sheet.duplicateRow(4, 2, true);
  sheet.getRow(3).commit();
  assert.equal(sheet.getCell('D6').formula, 'B4+$B$2');
  await writer.commit();
  check((await new Workbook().xlsx.load(writer.stream.read())).getWorksheet(), true);
});

test('a live error is checked before the master range changes', () => {
  const sheet = new Workbook().addWorksheet();
  const error = { error: '#N/A' };
  const master = sheet.getCell('B2');
  master.value = { formula: 'A1', shareType: 'shared', ref: 'B2:B3', result: error };
  sheet.getCell('B3').value = { sharedFormula: 'B2', result: 2 };
  error.error = 'invalid';
  assert.throws(() => sheet.duplicateRow(3, 2, true), /Excel error/);
  assert.equal(master.value.ref, 'B2:B3');
  assert.equal(sheet.findRow(4), undefined);
  error.error = '#DIV/0!';
  sheet.duplicateRow(3, 2, true);
  assert.equal(master.value.ref, 'B2:B5');
  assert.equal(master.result, error);
});
