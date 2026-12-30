import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';

function report(kind) {
  const sheet = new Workbook().addWorksheet('Report');
  sheet.fillFormula('C3:D4', 'A1+1', [2, 3, 4, 5], kind);
  sheet.getCell('D4').name = 'RemovedResult';
  sheet.getCell('D4').note = 'discard';
  return sheet;
}

for (const kind of ['shared', 'array']) {
  for (const axis of ['Rows', 'Columns']) {
    test(
      'splice' + axis + ' removes a whole ' + kind + ' group and moves later links',
      async () => {
        const sheet = report(kind);
        sheet.fillFormula(axis === 'Rows' ? 'C5:D6' : 'E3:F4', 'A1*2', [0, false, 6, 8]);
        sheet['splice' + axis](3, 2);
        const copy = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
        for (const current of [sheet, copy.getWorksheet()]) {
          assert.deepEqual(current.workbook.definedNames.getRanges('RemovedResult').ranges, []);
          assert.equal(current.getCell('D4').note, undefined);
          assert.equal(current.getCell('C3').value.ref, 'C3:D4');
          assert.equal(current.getCell('C3').result, 0);
          assert.equal(current.getCell('D3').result, false);
          assert.deepEqual(current.getCell('D4').value, { sharedFormula: 'C3', result: 8 });
          assert.equal(current.getCell('D4').formula, 'B2*2');
        }
      },
    );

    test(
      'splice' + axis + ' replaces a complete ' + kind + ' group with independent values',
      () => {
        const sheet = report(kind);
        const kept = sheet.getCell('E5');
        kept.value = 55;
        sheet['splice' + axis](3, 2, [null, null, 'left'], [null, null, null, 'right']);
        assert.equal(sheet.getCell('C3').value, 'left');
        assert.equal(sheet.getCell('D4').value, 'right');
        assert.equal(sheet.getCell('D3').value, null);
        assert.equal(sheet.getCell('C4').value, null);
        assert.equal(sheet.getCell('E5'), kept);
        assert.equal(kept.value, 55);
      },
    );
  }

  test(
    'one-row edits remove and shift horizontal ' + kind + ' groups without changing other rows',
    async () => {
      const sheet = report(kind);
      sheet.fillFormula('C6:D6', 'A1+1', [2, 3], kind);
      sheet.fillFormula('F6:G6', 'B2+2', [7, 8], kind);
      sheet.getRow(6).splice(3, 2, 42);
      const copy = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
      for (const current of [sheet, copy.getWorksheet()]) {
        assert.equal(current.getCell('C6').value, 42);
        assert.equal(current.getCell('D6').value, null);
        assert.equal(current.getCell('E6').value.ref, 'E6:F6');
        if (kind === 'shared') assert.equal(current.getCell('F6').value.sharedFormula, 'E6');
        else assert.equal(current.getCell('F6').value, 8);
        assert.equal(current.getCell('C3').value.ref, 'C3:D4');
      }
    },
  );

  test('invalid replacements leave the original ' + kind + ' group intact', () => {
    const sheet = report(kind);
    sheet.fillFormula('C5:D6', 'C2+1', [6, 7, 8, 9], kind);
    const first = sheet.getCell('C3'),
      last = sheet.getCell('D4');
    if (kind === 'array') {
      assert.throws(() => sheet.spliceRows(3, 3), /formula group C5:D6/i);
      assert.throws(() => sheet.spliceRows(4, 1), /formula group C3:D4/i);
      assert.throws(() => sheet.getRow(4).splice(3, 2), /formula group/i);
    }
    assert.throws(() => sheet.spliceColumns(3, 2, [], [NaN]), TypeError);
    assert.equal(sheet.getCell('C3'), first);
    assert.equal(sheet.getCell('D4'), last);
    assert.equal(last.name, 'RemovedResult');
    assert.equal(last.note, 'discard');
    assert.equal(first.value.ref, 'C3:D4');
    assert.equal(sheet.getCell('C5').value.ref, 'C5:D6');
  });
}

test('manual shared links can leave the removed interval of their master', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('B2').value = { formula: 'A1', result: 1 };
  sheet.getCell('C3').value = { sharedFormula: 'B2', result: 2 };
  sheet.getCell('D7').value = { sharedFormula: 'B2', result: 3 };
  sheet.spliceColumns(3, 1);
  assert.deepEqual(sheet.getCell('C7').value, { sharedFormula: 'B2', result: 3 });
  assert.equal(sheet.getCell('C7').formula, 'B6');
  sheet.spliceRows(2, 2);
  assert.deepEqual(sheet.getCell('C5').value, { formula: 'B4', result: 3 });
  sheet.spliceRows(2, 4);
  assert.equal(sheet.rowCount, 0);
});

test('removing a sparse array checks the last unallocated corner without materializing it', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('C3').value = { formula: 'A1+1', shareType: 'array', ref: 'C3:D1048576' };
  assert.throws(() => sheet.spliceRows(3, 1048573), /formula group/i);
  assert.equal(sheet.findRow(500000), undefined);
  sheet.spliceRows(3, 1048574);
  assert.equal(sheet.rowCount, 0);
  assert.equal(sheet.findRow(500000), undefined);
});

test('removing a group still validates invalid origins and manual links', () => {
  for (const value of [
    { sharedFormula: 'B2' },
    { formula: '1', shareType: 'array', ref: 'B2:C3' },
  ]) {
    const sheet = new Workbook().addWorksheet();
    sheet.getCell('C3').value = value;
    assert.throws(() => sheet.spliceRows(2, 2), /invalid.*formula/i);
    assert.deepEqual(sheet.getCell('C3').value, value);
  }
});

test('streaming splices discard complete groups only before row commit', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Stream');
  sheet.fillFormula('C3:D4', 'A1+1', [2, 3, 4, 5]);
  sheet.fillFormula('F3:G4', 'A1+2', [3, 4, 5, 6], 'array');
  sheet.getCell('E5').value = 55;
  sheet.spliceRows(3, 2);
  sheet.getRow(3).commit();
  assert.throws(() => sheet.spliceRows(3, 1), /commit/i);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  const current = copy.getWorksheet();
  assert.equal(current.getCell('E3').value, 55);
  assert.equal(current.getCell('C3').value, null);
  assert.equal(current.getCell('G4').value, null);
});
