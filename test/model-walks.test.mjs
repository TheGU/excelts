import { storedRow } from './sparse-handles.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

function makeSheet(values) {
  const sheet = new Workbook().addWorksheet('Walk');
  for (const [row, value] of values) sheet.getCell(row, 1).value = value;
  return sheet;
}

test('default worksheet and column walks retain pending handles when the model is replaced', () => {
  for (const column of [false, true]) {
    const sheet = makeSheet([
      [1, 'a'],
      [3, 'c'],
      [5, 'e'],
    ]);
    const replacement = makeSheet([
      [1, 'A'],
      [2, 'B'],
      [4, 'D'],
      [6, 'F'],
    ]);
    const third = sheet.getCell('A3');
    const outer = [],
      inner = [];
    const visit = (cell, n) => {
      outer.push([n, cell.value]);
      if (n === 1) {
        sheet.model = replacement.model;
        sheet.eachRow((row, index) => inner.push([index, row.getCell(1).value]));
        third.value = 'edited';
      } else if (n === 3) assert.equal(cell, third);
    };
    if (column) sheet.getColumn(1).eachCell(visit);
    else sheet.eachRow((row, n) => visit(row.getCell(1), n));
    assert.deepEqual(outer, [
      [1, 'a'],
      [3, 'edited'],
      [5, 'e'],
    ]);
    assert.deepEqual(inner, [
      [1, 'A'],
      [2, 'B'],
      [4, 'D'],
      [6, 'F'],
    ]);
    assert.equal(sheet.findRow(3), undefined);
  }
});

test('includeEmpty looks up each replacement row through the original last index', () => {
  const sheet = makeSheet([
    [1, 'a'],
    [3, 'c'],
    [5, 'e'],
  ]);
  const replacement = makeSheet([
    [1, 'A'],
    [2, 'B'],
    [4, 'D'],
    [6, 'F'],
  ]);
  const seen = [];
  sheet.getColumn(1).eachCell({ includeEmpty: true }, (cell, n) => {
    seen.push([n, cell.value]);
    if (n === 1) sheet.model = replacement.model;
  });
  assert.deepEqual(seen, [
    [1, 'a'],
    [2, 'B'],
    [3, null],
    [4, 'D'],
    [5, null],
  ]);
});

test('nested walks share old lazy rows without inserting them in a replacement worksheet', () => {
  const sheet = makeSheet([
    [1, 'start'],
    [3, 'title'],
  ]);
  sheet.mergeCells('A3:A5');
  const replacement = makeSheet([[1, 'new']]);
  replacement.mergeCells('B1:B8');
  const inner = [],
    outer = [];
  sheet.eachRow({ maxMergedCells: 2 }, (row, n) => {
    outer.push(row);
    if (n === 1)
      sheet.eachRow({ maxMergedCells: 2 }, (current, i) => {
        inner.push(current);
        if (i === 1) sheet.model = replacement.model;
      });
  });
  assert.deepEqual(
    outer.map((row) => row.number),
    [1, 3, 4, 5],
  );
  assert.equal(inner.length, outer.length);
  outer.forEach((row, i) => assert.equal(row, inner[i]));
  for (const row of outer.slice(1)) assert.equal(row.getCell(1).master, outer[1].getCell(1));
  assert.equal(storedRow(sheet, 4), undefined);
  assert.equal(storedRow(sheet, 5), undefined);
  assert.equal(sheet.getCell('B5').master.address, 'B1');
  assert.equal(sheet.getCell('A5').value, null);
});

test('a rejected worksheet model leaves the walk attached to live additions', () => {
  const sheet = makeSheet([
    [1, 'a'],
    [4, 'd'],
  ]);
  const invalid = sheet.model;
  invalid.rows.push(invalid.rows[0]);
  const seen = [];
  sheet.eachRow((row, n) => {
    seen.push(row.getCell(1).value);
    if (n === 1) {
      assert.throws(() => {
        sheet.model = invalid;
      }, /duplicate row/i);
      sheet.getCell('A2').value = 'b';
    }
  });
  assert.deepEqual(seen, ['a', 'b', 'd']);
});

test('a row cell walk keeps its own merge registry across worksheet replacement', () => {
  const sheet = makeSheet([[1, 'start']]);
  sheet.getCell('B1').value = 'title';
  sheet.mergeCells('B1:D1');
  const replacement = makeSheet([[1, 'new']]);
  replacement.mergeCells('A1:E1');
  const seen = [];
  sheet.getRow(1).eachCell((cell, n) => {
    seen.push(cell.value);
    if (n === 1) sheet.model = replacement.model;
  });
  assert.deepEqual(seen, ['start', 'title', 'title', 'title']);
  assert.equal(sheet.getCell('C1').value, 'new');
});

test('includeEmpty checks replacement merge limits even with the same number of merges', () => {
  const sheet = makeSheet([
    [1, 'a'],
    [5, 'e'],
  ]);
  sheet.mergeCells('B1:B2');
  const replacement = makeSheet([[1, 'new']]);
  replacement.mergeCells('B1:B10');
  const seen = [];
  assert.throws(
    () =>
      sheet.eachRow({ includeEmpty: true, maxMergedCells: 1 }, (_, n) => {
        seen.push(n);
        if (n === 1) sheet.model = replacement.model;
      }),
    /merged cell limit/i,
  );
  assert.deepEqual(seen, [1]);
  assert.equal(storedRow(sheet, 2), undefined);
});

test('an old merged tail cannot extend a shorter replacement sheet', () => {
  const sheet = makeSheet([
    [1, 'a'],
    [3, 'title'],
  ]);
  sheet.mergeCells('A3:A5');
  const replacement = makeSheet([[1, 'new']]);
  const seen = [];
  sheet.eachRow((row, n) => {
    seen.push(row.getCell(1).value);
    if (n === 1) sheet.model = replacement.model;
  });
  assert.deepEqual(seen, ['a', 'title', 'title', 'title']);
  assert.equal(sheet.rowCount, 1);
  assert.equal(sheet.lastRow.number, 1);
  assert.equal(sheet.getCell('A1').value, 'new');
});
