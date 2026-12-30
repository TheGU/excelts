import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

const dynamic = (value) => JSON.parse(JSON.stringify(value));

test('splice methods accept dynamically sourced mixed values', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Grid');
  const row = sheet.addRow(['left', 'right']);
  const values = dynamic([7, null, { formula: '1+1', result: 2 }]);
  row.splice(2, 0, ...values);
  assert.equal(row.getCell(2).value, 7);
  assert.equal(row.getCell(3).value, null);
  assert.deepEqual(row.getCell(4).value, { formula: '1+1', result: 2 });
  assert.equal(row.getCell(5).value, 'right');

  const rows = dynamic([
    [3, null, { formula: '2+2', result: 4 }],
    [false, 'tail'],
  ]);
  sheet.spliceRows(2, 0, ...rows);
  assert.equal(sheet.getCell('A2').value, 3);
  assert.equal(sheet.getCell('B2').value, null);
  assert.deepEqual(sheet.getCell('C2').value, { formula: '2+2', result: 4 });

  const columns = dynamic([
    [9, null, { formula: '3+3', result: 6 }],
    ['x', false],
  ]);
  sheet.spliceColumns(5, 0, ...columns);
  assert.equal(sheet.getCell('E1').value, 9);
  assert.equal(sheet.getCell('E2').value, null);
  assert.deepEqual(sheet.getCell('E3').value, { formula: '3+3', result: 6 });
});

test('invalid dynamically sourced splice values leave the grid and metadata intact', () => {
  for (const method of ['row', 'rows', 'columns']) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Grid');
    sheet.getCell('A1').value = 'a';
    sheet.getCell('B1').value = 2;
    sheet.getCell('A2').value = 3;
    sheet.getCell('C2').value = 'c';
    sheet.getCell('B1').font = { bold: true };
    book.definedNames.add('Grid!B1', 'Keep');
    const refs = ['A1', 'B1', 'A2', 'C2'];
    const cells = refs.map((address) => sheet.getCell(address));
    book.definedNames.add('Grid!C2', 'Tail');
    const grid = [sheet.getRow(1).values, sheet.getRow(2).values];
    const style = structuredClone(sheet.getCell('B1').style);
    const names = structuredClone(book.definedNames.model);
    const invalid = { formula: true };
    if (method === 'row') {
      assert.throws(() => sheet.getRow(1).splice(2, 0, ...dynamic([8, invalid])), TypeError);
    } else if (method === 'rows') {
      assert.throws(() => sheet.spliceRows(2, 0, ...dynamic([[8], [invalid]])), TypeError);
    } else {
      assert.throws(() => sheet.spliceColumns(2, 0, ...dynamic([[8, invalid]])), TypeError);
    }
    assert.deepEqual([sheet.getRow(1).values, sheet.getRow(2).values], grid);
    for (const [i, ref] of refs.entries()) assert.equal(sheet.getCell(ref), cells[i]);
    assert.equal(sheet.rowCount, 2);
    assert.equal(sheet.columnCount, 3);
    assert.deepEqual(sheet.getCell('B1').style, style);
    assert.deepEqual(book.definedNames.model, names);
  }
});
