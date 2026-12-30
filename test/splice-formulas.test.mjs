import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';

function report(kind = 'shared') {
  const book = new Workbook(),
    sheet = book.addWorksheet('Report');
  sheet.fillFormula('C3:D4', 'A1+$B$2', [0, false, 3, 4], kind);
  sheet.getCell('D4').note = 'Last';
  sheet.getCell('D4').name = 'EndOfGroup';
  return sheet;
}
for (const kind of ['shared', 'array']) {
  test(
    kind + ' formula groups keep source text, caches, names, notes and relative offsets',
    async () => {
      const sheet = report(kind);
      sheet.insertRows(3, [[], []]);
      sheet.spliceColumns(3, 0, []);
      function verify(s) {
        assert.deepEqual(s.getCell('D5').value, {
          formula: 'A1+$B$2',
          ref: 'D5:E6',
          shareType: kind,
          result: 0,
        });
        assert.equal(s.getCell('E6').note, 'Last');
        assert.equal(s.getCell('E6').name, 'EndOfGroup');
        if (kind === 'shared') {
          assert.deepEqual(s.getCell('E5').value, { sharedFormula: 'D5', result: false });
          assert.equal(s.getCell('E6').formula, 'B2+$B$2');
          assert.equal(s.getCell('E6').result, 4);
        } else {
          assert.equal(s.getCell('E5').value, false);
          assert.equal(s.getCell('E6').value, 4);
        }
      }
      verify(sheet);
      const copy = (
        await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer())
      ).getWorksheet();
      verify(copy);
      copy.spliceRows(1, 2);
      copy.spliceColumns(1, 1);
      assert.equal(copy.getCell('C3').value.ref, 'C3:D4');
      assert.equal(copy.getCell('D4').name, 'EndOfGroup');
      if (kind === 'shared') assert.equal(copy.getCell('D4').value.sharedFormula, 'C3');
    },
  );
  test(
    kind + ' cuts, replacements, local splices and bad insertions fail before publication',
    () => {
      const sheet = report(kind);
      for (const edit of [
        ...(kind === 'array'
          ? [
              () => sheet.insertRow(4, []),
              () => sheet.spliceColumns(4, 0, []),
              () => sheet.spliceRows(2, 2),
              () => sheet.spliceColumns(3, 1, []),
              () => sheet.getRow(3).splice(1, 0, 1),
            ]
          : [
              () => sheet.insertRow(4, [NaN]),
              () => sheet.spliceColumns(3, 1, [NaN]),
              () => sheet.getRow(3).splice(1, 0, NaN),
            ]),
        () => sheet.insertRow(1, [NaN]),
      ]) {
        assert.throws(edit);
        assert.equal(sheet.getCell('C3').value.ref, 'C3:D4');
        assert.equal(sheet.getCell('D4').name, 'EndOfGroup');
      }
    },
  );
}
test('manually linked followers move together without converting ordinary masters', async () => {
  const s = new Workbook().addWorksheet('Manual');
  const date = new Date('2025-02-01T00:00:00Z');
  s.getCell('B2').value = { formula: 'A1', result: date };
  s.getCell('D6').value = { sharedFormula: 'B2', result: { error: '#N/A' }, date1904: true };
  s.insertRow(4, []);
  s.spliceColumns(3, 0, []);
  assert.equal(s.getCell('E7').value.sharedFormula, 'B2');
  assert.equal(s.getCell('E7').formula, 'D6');
  s.spliceRows(4, 1);
  s.spliceColumns(3, 1);
  s.spliceRows(1, 1);
  s.spliceColumns(1, 0, []);
  assert.deepEqual(s.getCell('C1').value, { formula: 'A1', result: date });
  assert.deepEqual(s.getCell('E5').value, {
    sharedFormula: 'C1',
    result: { error: '#N/A' },
    date1904: true,
  });
  assert.equal(s.getCell('E5').formula, 'C5');
  const copy = await new Workbook().xlsx.load(await s.workbook.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('C1').value.ref, 'C1:E5');
});

test('a missing group follower at the worksheet boundary still blocks overflow', () => {
  for (const kind of ['shared', 'array']) {
    const s = new Workbook().addWorksheet();
    s.getCell('C3').value = { formula: 'A1', shareType: kind, ref: 'C3:XFD1048576' };
    assert.throws(() => s.insertRow(1, []), RangeError);
    assert.throws(() => s.spliceColumns(1, 0, []), RangeError);
    assert.equal(s.rowCount, 3);
    assert.equal(s.getCell('C3').value.ref, 'C3:XFD1048576');
  }
});
test('invalid groups cannot slide onto an unrelated master', () => {
  for (const value of [
    { sharedFormula: 'B2' },
    { sharedFormula: 'D4' },
    { sharedFormula: 'C3' },
    { formula: 'A1', ref: 'B2:C3', shareType: 'shared' },
  ]) {
    const s = new Workbook().addWorksheet();
    s.getCell('C3').value = value;
    assert.throws(() => s.insertRow(1, []), /formula/i);
    assert.deepEqual(s.getCell('C3').value, value);
  }
});
test('a streaming sheet moves a shared group only before row commit', async () => {
  const w = new stream.xlsx.WorkbookWriter(),
    s = w.addWorksheet('Report');
  s.fillFormula('C3:D4', 'A1', [1, 2, 3, 4]);
  s.insertRow(1, ['Title']);
  s.getRow(1).commit();
  assert.throws(() => s.spliceColumns(1, 0, []), /commit/);
  await w.commit();
  const copy = await new Workbook().xlsx.load(w.stream.read());
  assert.equal(copy.getWorksheet().getCell('D5').formula, 'B2');
  assert.equal(copy.getWorksheet().getCell('C4').value.ref, 'C4:D5');
});
