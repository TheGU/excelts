import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

test('moving a duplicate retains shared cell and row edits across insertions and deletions', () => {
  for (const [move, index] of [
    [(sheet) => sheet.insertRow(2, ['add']), 4],
    [(sheet) => sheet.spliceRows(2, 1), 2],
    [(sheet) => sheet.duplicateRow(1, 1, true), 4],
  ]) {
    const sheet = new Workbook().addWorksheet('Styles');
    const source = sheet.addRow([1]);
    source.style = { font: { size: 11 } };
    source.getCell(1).font = { size: 12 };
    sheet.duplicateRow(1, 2, true);
    move(sheet);
    const dest = sheet.getRow(index);
    assert.equal(dest.style, source.style);
    assert.equal(dest.getCell(1).style, source.getCell(1).style);
    source.font.size = 14;
    source.getCell(1).font.size = 21;
    assert.equal(dest.font.size, 14);
    assert.equal(dest.getCell(1).font.size, 21);
    dest.getCell(1).value = 9;
    assert.equal(source.getCell(1).value, 1);
  }
});

test('cell and column splices retain assigned styles and keys across width changes', () => {
  for (const axis of ['column', 'cell']) {
    for (const delta of [-1, 0, 1]) {
      const sheet = new Workbook().addWorksheet('Styles');
      const colStyle = { font: { size: 10 }, numFmt: '0%' };
      const cellStyle = { font: { size: 11 }, numFmt: '0%' };
      sheet.columns = [{ key: 'a' }, { key: 'b' }, { key: 'c', style: colStyle }];
      sheet.addRow([1, 2, 3]);
      sheet.getCell('A1').style = cellStyle;
      sheet.getCell('C1').style = cellStyle;
      const column = sheet.getColumn(3).style;
      if (axis === 'column')
        sheet.spliceColumns(2, delta === 1 ? 0 : 1, ...(delta === -1 ? [] : [[9]]));
      else sheet.getRow(1).splice(2, delta === 1 ? 0 : 1, ...(delta === -1 ? [] : [9]));
      const moved = sheet.getCell(1, 3 + delta);
      const movedColumn = sheet.getColumn('c');
      assert.equal(moved.value, 3);
      assert.equal(moved.style, cellStyle);
      assert.equal(movedColumn.style, column);
      assert.equal(movedColumn.number, axis === 'column' ? 3 + delta : 3);
      column.font.size = 17;
      cellStyle.font.size = 18;
      sheet.getCell('A1').style.numFmt = '0.00';
      assert.equal(movedColumn.font.size, 17);
      assert.equal(moved.font.size, 18);
      assert.equal(moved.numFmt, '0.00');
      sheet.getCell('A1').numFmt = '0.000';
      assert.equal(moved.numFmt, '0.00');
      assert.equal(moved.style, cellStyle);
    }
  }
});

test('moving a styled original leaves an inherited insertion independent and preserves blanks', () => {
  const sheet = new Workbook().addWorksheet('Styles');
  const original = sheet.addRow([1]);
  original.getCell(5).font = { italic: true };
  const blank = original.getCell(5).style;
  sheet.insertRow(1, [2], 'o+');
  assert.equal(sheet.getCell('E2').style, blank);
  assert.notEqual(sheet.getCell('E1').style, blank);
  blank.font.italic = false;
  assert.equal(sheet.getCell('E2').font.italic, false);
  assert.equal(sheet.getCell('E1').font.italic, true);
});

test('invalid live styles abort cell and worksheet moves before keys, names or rows change', () => {
  for (const move of [
    (sheet) => sheet.getRow(1).splice(1, 0, 9),
    (sheet) => sheet.spliceColumns(1, 0, [9]),
    (sheet) => sheet.insertRow(1, [9]),
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Styles');
    sheet.columns = [{ key: 'a' }, { key: 'b' }];
    sheet.addRow([1, 2]);
    book.definedNames.add('Styles!B1', 'Point');
    const original = sheet.getCell('B1');
    original.font = { size: 12 };
    original.font.size = -1;
    assert.throws(() => move(sheet));
    assert.equal(sheet.getCell('B1'), original);
    assert.equal(sheet.getColumn('b').number, 2);
    assert.deepEqual(book.definedNames.getRanges('Point').ranges, ['Styles!$B$1']);
    assert.equal(sheet.getCell('A1').value, 1);
  }
});

test('a move validates a shared editor once and later moves validate it again', () => {
  const sheet = new Workbook().addWorksheet('Styles');
  const font = { size: 12 };
  sheet.getCell('A1').style = { font };
  sheet.getCell('A1').value = 2;
  sheet.duplicateRow(1, 100, true);
  let reads = 0;
  Object.defineProperty(font, 'size', {
    get() {
      reads++;
      return 12;
    },
    configurable: true,
  });
  sheet.insertRow(1, ['prefix']);
  const first = reads;
  assert.ok(first > 0 && first < 10, `font validated ${first} times`);
  reads = 0;
  sheet.spliceColumns(1, 0, ['column']);
  assert.equal(reads, first);
  Object.defineProperty(font, 'size', { value: -2 });
  assert.throws(() => sheet.insertRow(1, ['invalid']));
  assert.equal(sheet.getCell('B2').value, 2);
});

test('moving a column validates its live font only once', () => {
  const sheet = new Workbook().addWorksheet('Styles');
  const font = { size: 12 };
  sheet.getColumn(2).font = font;
  let reads = 0;
  Object.defineProperty(font, 'size', {
    get() {
      reads++;
      return 12;
    },
  });
  sheet.spliceColumns(1, 0, [1]);
  assert.equal(reads, 1);
  assert.equal(sheet.getColumn(3).font, font);
});
