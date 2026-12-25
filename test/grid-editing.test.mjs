import { storedRow } from './sparse-handles.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

function fixture() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.columns = [
    { key: 'id', width: 11 },
    { key: 'tag', width: 22 },
    { key: 'qty', width: 33 },
  ];
  sheet.addRows([
    [1, 'abc', 2],
    [2, 'def', 4],
    [3, 'ghi', 6],
  ]);
  sheet.getRow(1).height = 16;
  sheet.getRow(2).height = 21;
  sheet.getCell('B1').font = { bold: true };
  sheet.getCell('B2').numFmt = '0.00';
  sheet.getCell('E1').font = { italic: true };
  book.definedNames.add('Data!B1:B3', 'Items');
  return sheet;
}
test('row insertion inherits previous or original formatting including optional blank cells', () => {
  const s = fixture();
  const inserted = s.insertRows(2, [[7], { id: 8 }], 'i+');
  assert.deepEqual(
    inserted.map((r) => r.number),
    [2, 3],
  );
  assert.equal(inserted[1].getCell('id').value, 8);
  assert.equal(inserted[1].height, 16);
  assert.equal(inserted[0].getCell('B').font.bold, true);
  assert.equal(inserted[1].getCell('E').font.italic, true);
  assert.equal(s.getCell('B4').numFmt, '0.00');
  assert.deepEqual(s.workbook.definedNames.getRanges('Items').ranges, [
    'Data!$B$1',
    'Data!$B$4:$B$5',
  ]);
  const original = s.insertRow(4, [9, 'old'], 'o');
  assert.equal(original.height, 21);
  assert.equal(original.getCell('B').numFmt, '0.00');
  const appended = s.addRow([10], 'i');
  assert.equal(appended.number, 7);
  const t = fixture();
  t.spliceRows(2, 2);
  const more = t.addRows([[1], [2]], 'i');
  assert.equal(more[0].getCell('B').font.bold, true);
  assert.equal(more[1].getCell('B').font, undefined);
  assert.equal(more[0].getCell('E').font, undefined);
});
test('duplicate with insertion and overwrite preserves values, blank styles and heights', async () => {
  const s = fixture();
  s.duplicateRow(1, 2, true);
  assert.equal(s.rowCount, 5);
  assert.equal(s.getCell('A4').value, 2);
  assert.equal(s.getCell('E3').font.italic, true);
  s.duplicateRow(4, 1, false);
  assert.equal(s.rowCount, 5);
  assert.equal(s.getCell('B5').value, 'def');
  s.getCell('B5').value = 'copy';
  assert.equal(s.getCell('B4').value, 'def');
  const copy = (await new Workbook().xlsx.load(await s.workbook.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('B5').numFmt, '0.00');
  assert.equal(copy.getRow(5).height, 21);
});
test('column splicing moves keys, values, formats and names without replaying headers', () => {
  const s = fixture();
  s.getColumn(2).header = 'Title';
  s.getCell('B1').value = 'edited';
  s.spliceColumns(2, 0, ['X', 'Y']);
  assert.equal(s.getColumn('tag').number, 3);
  assert.equal(s.getColumn(3).width, 22);
  assert.equal(s.getCell('C1').value, 'edited');
  assert.equal(s.getCell('B2').value, 'Y');
  assert.equal(s.getCell('B3').value, null);
  assert.equal(s.getCell('C2').numFmt, '0.00');
  assert.deepEqual(s.workbook.definedNames.getRanges('Items').ranges, ['Data!$C$1:$C$3']);
  s.spliceColumns(3, 1);
  assert.equal(s.getColumnKey('tag'), undefined);
  assert.equal(s.getColumn('qty').number, 3);
  assert.deepEqual(s.workbook.definedNames.getRanges('Items').ranges, []);
});
test('single-row splice shifts cells and styles on that row only', () => {
  const s = fixture(),
    row = s.getRow(2);
  row.splice(1, 1, 7, 8);
  assert.deepEqual(row.values.slice(1), [7, 8, 'def', 4]);
  assert.equal(row.getCell(3).numFmt, '0.00');
  assert.equal(s.getCell('B1').value, 'abc');
  row.splice(2, 2);
  assert.deepEqual(row.values.slice(1), [7, 4]);
});
test('invalid or overflowing edits preserve sparse rows, columns and existing names', () => {
  const s = fixture();
  s.getCell('XFD1048576').value = 'edge';
  assert.throws(() => s.insertRow(1, ['bad']));
  assert.throws(() => s.spliceColumns(2, 0, ['bad']));
  assert.equal(s.getCell('XFD1048576').value, 'edge');
  assert.equal(s.findRow(500000), undefined);
  assert.throws(() => s.spliceRows(2, 1, [1], [NaN]));
  assert.throws(() => s.spliceColumns(1, 1, [1, NaN]));
  assert.equal(s.getCell('A1').value, 1);
  assert.equal(s.getCell('B2').value, 'def');
  s.spliceRows(2, 1);
  assert.equal(s.getCell('XFD1048575').value, 'edge');
  assert.equal(s.findRow(500000), undefined);
  assert.deepEqual(s.workbook.definedNames.getRanges('Items').ranges, ['Data!$B$1:$B$2']);
});
test('grid edits resize merged ranges and keep the expressions of divided formula groups', () => {
  const s = fixture();
  s.mergeCells('B8:C9');
  assert.throws(() => s.getRow(8).splice(1, 0, 2), /merged range/);
  s.spliceRows(8, 1);
  assert.deepEqual(s.model.merges, ['B8:C8']);
  s.unMergeCells('B8');
  s.fillFormula('A11:B12', 'C2');
  s.insertRow(12, []);
  assert.equal(s.getCell('A11').value.ref, 'A11:B13');
  assert.equal(s.getCell('B13').formula, 'D4');
  s.spliceColumns(1, 1);
  assert.deepEqual(s.getCell('A11').value, { formula: 'C2' });
  assert.deepEqual(s.getCell('A13').value, { formula: 'C4' });
});

test('named range overflow aborts the entire edit and row address records resolve the same cell', () => {
  const s = fixture();
  const cell = s.getCell('B2');
  assert.equal(s.getRow(2).getCellEx(cell.fullAddress), cell);
  assert.throws(() => s.getRow(1).getCellEx(cell.fullAddress));
  s.workbook.definedNames.add('Data!XFD8', 'Edge');
  assert.throws(() => s.spliceColumns(2, 0, ['new']));
  assert.equal(s.getCell('B2'), cell);
  assert.equal(s.getColumn('tag').number, 2);
  assert.deepEqual(s.workbook.definedNames.getRanges('Items').ranges, ['Data!$B$1:$B$3']);
});

test('shrinking column splices clear old handles without losing the allocated width', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const source = sheet.getCell('G11');
  source.value = 11;
  source.note = 'Prime';
  source.font = { bold: true };
  sheet.getColumn(5).outlineLevel = 1;
  sheet.getColumn(7);
  sheet.spliceColumns(3, 2);
  assert.equal(sheet.columnCount, 7);
  assert.equal(sheet.actualColumnCount, 1);
  assert.equal(sheet.getRow(11).cellCount, 7);
  assert.equal(sheet.getRow(11).actualCellCount, 1);
  assert.equal(sheet.getColumn(3).width, 9);
  assert.equal(sheet.findCell('E11').value, 11);
  assert.equal(sheet.findCell('E11').note, 'Prime');
  assert.equal(sheet.findCell('E11').font.bold, true);
  const cleared = sheet.findCell('G11');
  assert.equal(cleared.value, null);
  assert.equal(cleared.note, undefined);
  assert.equal(cleared.font, undefined);
  assert.equal(sheet.findCell('F11'), undefined);
  sheet.spliceColumns(3, 1, [1], ['one']);
  assert.equal(sheet.columnCount, 8);
  assert.equal(sheet.getRow(11).cellCount, 8);
  assert.equal(sheet.findCell('F11').value, 11);
  assert.equal(sheet.findRow(10), undefined);
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(saved.getWorksheet().columnCount, 6);
  assert.equal(saved.getWorksheet().findCell('H11'), undefined);
});

test('a shrinking row splice preserves only the previously allocated sparse positions', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.getRow(1048576);
  row.getCell(1).value = 'left';
  row.getCell(16384).value = 'right';
  row.splice(2, 1);
  assert.equal(row.cellCount, 16384);
  assert.equal(row.actualCellCount, 2);
  assert.equal(row.findCell(16383).value, 'right');
  assert.equal(row.findCell(16384).value, null);
  assert.equal(row.findCell(2), undefined);
  assert.equal(row.allocatedCells().length, 3);
  assert.equal(sheet.findRow(1048575), undefined);
  row.splice(2, 0, 'new');
  assert.equal(row.findCell(16384).value, 'right');
  row.getCell(16384).value = null;
  row.getCell(16384).note = 'keep';
  assert.throws(() => row.splice(2, 0, 'another'), RangeError);
  assert.equal(row.findCell(16384).note, 'keep');
});

test('grouped columns receive a default export width without overriding a sheet default', async () => {
  const book = new Workbook();
  const standard = book.addWorksheet('Standard');
  const custom = book.addWorksheet('Custom', { properties: { defaultColWidth: 14 } });
  for (const sheet of [standard, custom]) sheet.getColumn(5).outlineLevel = 1;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('Standard').getColumn(5).width, 9);
  assert.equal(copy.getWorksheet('Custom').properties.defaultColWidth, 14);
  assert.equal(copy.getWorksheet('Custom').getColumn(5).width, undefined);
});

test('insertion through gaps uses the preceding row or each shifted original', () => {
  for (const style of ['i+', 'o+']) {
    const sheet = new Workbook().addWorksheet();
    sheet.getColumn('B').numFmt = '0.00';
    for (let n = 1; n <= 3; n++) {
      const source = sheet.addRow([n, , , n]);
      source.height = 18 + n;
      source.font = { name: 'Source' + n };
    }
    const added = sheet.insertRows(
      2,
      [
        [4, 5],
        [6, 7],
      ],
      style,
    );
    for (const [index, row] of added.entries()) {
      const source = style === 'i+' ? 1 : index + 2;
      assert.equal(row.height, 18 + source);
      assert.equal(row.getCell(2).font.name, 'Source' + source);
      assert.equal(row.getCell(2).numFmt, '0.00');
      assert.equal(row.findCell(3).font.name, 'Source' + source);
      assert.equal(row.getCell(3).value, null);
      assert.equal(row.getCell(4).value, null);
      assert.equal(row.cellCount, 4);
      assert.equal(row.actualCellCount, 2);
    }
    assert.equal(
      sheet.getRow(style === 'i+' ? 1 : 4).findCell(3).font.name,
      style === 'i+' ? 'Source1' : 'Source2',
    );
  }
});

test('inserted rows below a merge inherit follower formatting without linking values', async () => {
  for (const style of ['i', 'i+']) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Heading');
    sheet.getCell('B1').font = { bold: true };
    sheet.mergeCells('B1:D2');
    const row = sheet.insertRow(3, ['new', 2, 3, 4], style);
    assert.equal(row.getCell(3).font.bold, true);
    assert.equal(row.getCell(3).isMerged, false);
    assert.equal(storedRow(sheet, 2), undefined);
    assert.equal(sheet.getCell('B1').value, null);
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(copy.getCell('C3').font.bold, true);
    assert.equal(copy.getCell('C3').value, 3);
  }
});

test('failed insertions never fill previous-row gaps or partially move names', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const previous = sheet.addRow([1, , , 4]);
  const original = sheet.addRow([2]);
  book.definedNames.add('Data!A2', 'Start');
  assert.throws(() => sheet.insertRows(2, [[5], [NaN]], 'i+'), TypeError);
  assert.equal(previous.findCell(2), undefined);
  book.definedNames.add('Data!A1048576', 'Edge');
  assert.throws(() => sheet.insertRows(2, [[5], [6]], 'i+'), RangeError);
  assert.equal(previous.findCell(2), undefined);
  assert.equal(sheet.getRow(2), original);
  assert.equal(sheet.rowCount, 2);
  assert.deepEqual(book.definedNames.getRanges('Start').ranges, ['Data!$A$2']);
});

test('row insertion moves intact merges with their master, shared and detached formatting', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.mergeCells('A1:B1');
  sheet.getCell('A1').value = 'upper';
  const master = sheet.getCell('B3');
  master.value = 'moving';
  master.note = 'kept';
  master.font = { bold: true };
  sheet.mergeCells('B3:D5');
  sheet.getCell('D5').style = { numFmt: '0%' };
  const shared = sheet.getCell('C4').style;
  master.style = { font: { italic: true } };
  sheet.getCell('F4').value = 9;
  sheet.getCell('G4').font = { underline: true };
  sheet.mergeCellsWithoutStyle('F4:G4');
  book.definedNames.add('Data!B3', 'Heading');
  sheet.insertRows(3, [
    [1, 'added'],
    [2, 'second'],
  ]);
  assert.deepEqual(sheet.model.merges, ['A1:B1', 'B5:D7', 'F6:G6']);
  assert.equal(sheet.getCell('B1').value, 'upper');
  assert.equal(sheet.getCell('B3').value, 'added');
  assert.equal(sheet.getCell('B4').value, 'second');
  assert.equal(sheet.getCell('B5').note, 'kept');
  assert.equal(sheet.getCell('B5').font.italic, true);
  assert.equal(sheet.getCell('D7').numFmt, '0%');
  assert.equal(sheet.getCell('C6').style, shared);
  assert.equal(sheet.getCell('C7').style, shared);
  assert.equal(sheet.getCell('G6').font.underline, true);
  assert.equal(sheet.getCell('G6').value, 9);
  assert.deepEqual(book.definedNames.getRanges('Heading').ranges, ['Data!$B$5']);
  sheet.getCell('C6').value = 'changed';
  assert.equal(sheet.getCell('B5').value, 'changed');
  assert.equal(master.value, 'moving');
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('D7').master.address, 'B5');
  assert.equal(copy.getCell('D7').value, 'changed');
  assert.equal(copy.getCell('D7').numFmt, '0%');
  assert.equal(copy.getCell('G6').master.address, 'F6');
  sheet.unMergeCells('B5');
  assert.equal(sheet.getCell('C6').value, null);
  assert.equal(sheet.getCell('D7').value, null);
  sheet.mergeCells('B5:C6');
  assert.equal(sheet.getCell('C6').value, 'changed');
});

test('repeated insertion keeps tall merges sparse and validates the unallocated bottom row', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A2').value = 'heading';
  sheet.mergeCells('A2:XFD1048574');
  sheet.insertRow(1, [1]);
  sheet.spliceRows(2, 0, [2]);
  assert.equal(sheet.rowCount, 1048576);
  assert.equal(storedRow(sheet, 500000), undefined);
  assert.throws(() => sheet.insertRow(1, ['overflow']), RangeError);
  assert.equal(storedRow(sheet, 1048576), undefined);
  assert.equal(sheet.getCell('XFD1048576').master.address, 'A4');
  assert.equal(sheet.getCell('XFD1048576').value, 'heading');
  assert.equal(sheet.getCell('A1').value, 1);
});

test('insertion rejects invalid inputs, values inside merges and linked cells without publishing staged rows', () => {
  const sheet = new Workbook().addWorksheet('Data');
  sheet.getCell('B2').value = 'original';
  sheet.mergeCells('B2:C3');
  const follower = sheet.getCell('C3');
  assert.throws(() => sheet.insertRows(2, [[1, 'new'], [NaN]]), TypeError);
  assert.throws(() => sheet.insertRow(3, ['kept', 'hidden']), /at B3 into merged cells B2:C4/);
  sheet.getCell('G5').merge(sheet.getCell('E5'));
  assert.throws(() => sheet.insertRow(2, [1]), /linked/);
  assert.equal(sheet.getCell('C3'), follower);
  assert.equal(follower.master.address, 'B2');
  assert.equal(follower.value, 'original');
  assert.deepEqual(sheet.model.merges, ['B2:C3']);
});

test('original formatting sees shifted lazy followers and name overflow leaves the live merge untouched', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('B2').value = 12;
  sheet.getCell('B2').numFmt = '0%';
  sheet.mergeCells('B2:D2');
  sheet.insertRow(2, ['new'], 'o+');
  assert.equal(sheet.getCell('D2').numFmt, '0%');
  assert.equal(sheet.getCell('D2').isMerged, false);
  const master = sheet.getCell('B3');
  const follower = sheet.getCell('D3');
  book.definedNames.add('Data!A1048576', 'Limit');
  assert.throws(() => sheet.insertRow(3, [1, 'overlap']), RangeError);
  assert.equal(sheet.getCell('B3'), master);
  assert.equal(follower.master, master);
  assert.equal(follower.value, 12);
  assert.deepEqual(sheet.model.merges, ['B3:D3']);
});

function groupedSheet() {
  const sheet = new Workbook().addWorksheet('Grid');
  sheet.getCell('A1').value = 'old';
  sheet.getCell('B4').value = 'old';
  sheet.getCell('C4').value = 'Anchor';
  sheet.mergeCells('C4:D5');
  sheet.addTable({
    name: 'Items',
    ref: 'F4',
    columns: [{ name: 'Key' }, { name: 'Units' }],
    rows: [['A', 42]],
  });
  sheet.fillFormula('I4:J5', 'G5*2', [84, 1, 2, 3]);
  sheet.fillFormula('L4:M5', 'G5+1', [43, 2, 3, 4], 'array');
  sheet.getCell('G5').name = 'Stock';
  return sheet;
}

function checkGroups(sheet) {
  assert.equal(sheet.getCell('D5').master.address, 'C4');
  assert.equal(sheet.getCell('D5').value, 'Anchor');
  assert.equal(sheet.getTable('Items').model.tableRef, 'F4:G5');
  assert.equal(sheet.getCell('G5').value, 42);
  assert.equal(sheet.getCell('J5').formula, 'H6*2');
  assert.equal(sheet.getCell('J5').result, 3);
  assert.equal(sheet.getCell('L4').value.ref, 'L4:M5');
  assert.equal(sheet.getCell('M5').value, 4);
  assert.deepEqual(sheet.getCell('G5').names, ['Stock']);
}

for (const [name, replace, address, expected] of [
  ['rows', (sheet) => sheet.spliceRows(2, 2, ['one'], ['two']), 'A3', 'two'],
  ['columns', (sheet) => sheet.spliceColumns(1, 2, ['one'], ['two']), 'B1', 'two'],
  ['local cells', (sheet) => sheet.getRow(4).splice(1, 2, 'one', 'two'), 'B4', 'two'],
  ['duplicated rows', (sheet) => sheet.duplicateRow(1, 2, false), 'A3', 'old'],
]) {
  test(
    'equal replacement of ' + name + ' leaves adjacent ranges and named cells unchanged',
    async () => {
      const sheet = groupedSheet();
      const master = sheet.getCell('C4');
      const follower = sheet.getCell('D5');
      const table = sheet.getTable('Items');
      replace(sheet);
      assert.equal(sheet.getCell(address).value, expected);
      assert.equal(sheet.getCell('C4'), master);
      assert.equal(follower.master, master);
      assert.equal(sheet.getTable('Items'), table);
      checkGroups(sheet);
      const copy = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
      checkGroups(copy.getWorksheet());
    },
  );
}

test('equal replacements reject overlap including unallocated followers and leave the grid intact', () => {
  const sheet = groupedSheet();
  for (const [column, message] of [
    [6, /table/i],
    [7, /table/i],
    [12, /formula/i],
    [13, /formula/i],
  ]) {
    assert.throws(() => sheet.spliceColumns(column, 1, ['bad']), message);
    assert.throws(() => sheet.getRow(5).splice(column, 1, 'bad'), message);
    checkGroups(sheet);
  }
  for (const column of [3, 4]) {
    assert.throws(() => sheet.getRow(5).splice(column, 1, 'bad'), /merge/i);
    checkGroups(sheet);
  }
  const hidden = [, , , , 'hidden'];
  assert.throws(() => sheet.spliceColumns(4, 0, hidden), /merged cells C4:E5/);
  assert.throws(() => sheet.spliceRows(3, 2, [], []), /header row of table Items/);
  assert.throws(() => sheet.duplicateRow(1, 3, false), /header row of table Items/);
  assert.throws(() => sheet.spliceColumns(1, 2, [1], [NaN]), TypeError);
  assert.equal(sheet.getCell('A1').value, 'old');
  assert.equal(sheet.getCell('B4').value, 'old');
  checkGroups(sheet);
});

test('equal replacements protect direct links and references only where a cell is replaced', () => {
  const sheet = new Workbook().addWorksheet();
  const master = sheet.getCell('E5');
  master.value = 'direct';
  const follower = sheet.getCell('G5');
  follower.merge(master);
  const referenced = sheet.getCell('I5');
  referenced.addMergeRef();
  sheet.spliceRows(1, 1, [1]);
  sheet.spliceColumns(2, 1, [2]);
  sheet.getRow(5).splice(6, 1, 'between');
  for (const address of [5, 7, 9]) {
    assert.throws(() => sheet.getRow(5).splice(address, 1, 'bad'), /linked/i);
    assert.throws(() => sheet.spliceColumns(address, 1, []), /linked/i);
  }
  assert.equal(follower.master, master);
  assert.equal(follower.value, 'direct');
  assert.equal(sheet.getCell('F5').value, 'between');
  assert.throws(() => sheet.spliceRows(5, 1, ['bad']), /linked/i);
  referenced.releaseMergeRef();
});

test('equal-size changes before a full-height merge remain sparse and keep edge coordinates', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('C1').value = 'edge';
  sheet.mergeCells('C1:XFD1048576');
  sheet.spliceColumns(1, 2, ['one'], ['two']);
  assert.equal(storedRow(sheet, 500000), undefined);
  assert.equal(sheet.getCell('XFD1048576').master.address, 'C1');
  assert.equal(sheet.getCell('B1').value, 'two');
  assert.throws(() => sheet.getRow(500000).splice(3, 1, 'bad'), /merge/i);
});

test('column splices expose spare handles independently of data and lastColumn', () => {
  for (const [row, start, remove, insert, widths, dataWidth, occupied] of [
    [['a', 'b', 'c'], 2, 0, [['n']], [12, undefined, 13, 14, 9], 4, 4],
    [['a', 'b', 'c'], 2, 1, [], [12, 14, 9, undefined], 3, 2],
    [['a'], 2, 0, [['n']], [12, undefined, 13, 14], 2, 2],
    [['a'], 5, 0, [['n']], [12, 13, 14, undefined, undefined, 9], 5, 2],
    [undefined, 2, 0, [[]], [12, undefined, 13, 14], 0, 0],
    [undefined, 2, 3, [], [12, 9, 9, undefined, undefined, undefined], 0, 0],
    [undefined, 5, 1, [], [12, 13, 14], 0, 0],
  ]) {
    const sheet = new Workbook().addWorksheet();
    sheet.columns = [12, 13, 14].map((width) => ({ width }));
    if (row) sheet.addRow(row);
    const before = sheet.columns.slice();
    sheet.spliceColumns(start, remove, ...insert);
    assert.deepEqual(
      sheet.columns.map((column) => column.width),
      widths,
    );
    before.forEach((column, index) => assert.equal(column, sheet.columns[index]));
    assert.equal(sheet.columnCount, dataWidth);
    assert.equal(sheet.actualColumnCount, occupied);
    assert.equal(sheet.lastColumn?.number, dataWidth || undefined);
    assert.equal(sheet.columns.length, widths.length);
  }
});

test('column handles created by a sparse splice survive model edits without extra cell values', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Spare');
  sheet.getCell('E1').value = 'last';
  sheet.spliceColumns(2, 0, ['new']);
  assert.deepEqual(
    sheet.columns.map((column) => column.width),
    [undefined, undefined, 9, 9, 9, 9, 9],
  );
  assert.deepEqual(
    sheet
      .getRow(1)
      .allocatedCells()
      .map((cell) => cell.col),
    [2, 6],
  );
  assert.equal(sheet.lastColumn.number, 6);
  const copy = new Workbook();
  copy.model = book.model;
  const spare = copy.getWorksheet().columns[6];
  assert.equal(spare.number, 7);
  assert.equal(spare.width, 9);
  spare.key = 'extra';
  copy.getWorksheet().addRow({ extra: 'written' });
  const reopened = (await new Workbook().xlsx.load(await copy.xlsx.writeBuffer())).getWorksheet();
  assert.equal(reopened.getCell('G2').value, 'written');
  assert.equal(reopened.findCell('G1'), undefined);
  assert.equal(reopened.getCell('F1').value, 'last');
});

test('spare blank columns stop at XFD and allow the reverse edit', () => {
  const sheet = new Workbook().addWorksheet();
  const original = sheet.getColumn(16383);
  original.key = 'edge';
  original.width = 24;
  sheet.getCell('XFC1').value = 'end';
  sheet.spliceColumns(16383, 0, ['before']);
  assert.equal(sheet.columns.length, 16384);
  const last = sheet.getColumn('edge');
  assert.equal(last.number, 16384);
  assert.equal(last.width, 24);
  assert.equal(sheet.getCell('XFD1').value, 'end');
  sheet.spliceColumns(16383, 1);
  assert.equal(sheet.columns.length, 16384);
  assert.equal(sheet.getColumn('edge'), original);
  sheet.spliceColumns(16383, 0, ['again']);
  assert.equal(sheet.columns.length, 16384);
  assert.equal(sheet.getColumn('edge'), last);
  assert.equal(sheet.getCell('XFD1').value, 'end');
  assert.equal(sheet.getCell('XFC1').value, 'again');
});

test('a width overriding the sheet default at XFD cannot be dropped as a spare handle', () => {
  const sheet = new Workbook().addWorksheet('Custom', { properties: { defaultColWidth: 14 } });
  const edge = sheet.getColumn(16384);
  edge.width = 9;
  assert.throws(() => sheet.spliceColumns(16384, 0, ['outside']), RangeError);
  assert.equal(sheet.getColumn(16384), edge);
  assert.equal(edge.width, 9);
  assert.equal(sheet.rowCount, 0);
});

test('column shifts check the final coordinate before editing handles or active aliases', () => {
  const sheet = new Workbook().addWorksheet();
  const edge = sheet.getColumn(16384);
  edge.key = 'edge';
  edge.hidden = true;
  sheet.setColumnKey('alias', edge);
  assert.throws(() => sheet.spliceColumns(16384, 0, ['outside']), RangeError);
  assert.equal(sheet.getColumn('edge'), edge);
  assert.equal(sheet.getColumn('alias'), edge);
  assert.equal(edge.hidden, true);
  assert.equal(sheet.rowCount, 0);
  sheet.spliceColumns(16383, 1);
  assert.equal(sheet.getColumn('edge').number, 16383);
  assert.equal(sheet.getColumn('alias'), edge);
  assert.equal(edge.key, undefined);
  assert.equal(edge.hidden, false);
});

test('overlapping column replacements retain handles, hidden flags and key bindings', async () => {
  for (const [remove, insert] of [
    [1, 1],
    [2, 2],
    [1, 2],
    [2, 1],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Report');
    sheet.columns = ['first', 'code', 'price', 'last'].map((key) => ({
      key,
      hidden: key === 'code' || key === 'price',
      width: 18,
      header: key,
      outlineLevel: 2,
      style: { numFmt: '0.00' },
    }));
    const replaced = sheet.columns.slice(1, 1 + Math.min(remove, insert));
    sheet.setColumnKey('alias', replaced[0]);
    sheet.spliceColumns(2, remove, ...Array.from({ length: insert }, (_, i) => ['new' + i]));
    for (const [i, column] of replaced.entries()) {
      const key = i === 0 ? 'code' : 'price';
      assert.equal(sheet.getColumn(i + 2), column);
      assert.equal(sheet.getColumnKey(key), column);
      assert.equal(column.key, undefined);
      assert.equal(column.header, undefined);
      assert.equal(column.hidden, true);
      assert.equal(column.width, undefined);
      assert.equal(column.outlineLevel, 0);
      assert.equal(column.numFmt, undefined);
      assert.equal(sheet.getCell(1, i + 2).value, 'new' + i);
    }
    assert.equal(sheet.getColumnKey('alias'), replaced[0]);
    assert.equal(sheet.addRow({ code: 7, alias: 8 }).getCell(2).value, 8);
    if (remove > insert) assert.equal(sheet.getColumnKey('price'), undefined);
    assert.equal(sheet.getColumnKey('last').number, 4 + insert - remove);

    const clone = new Workbook();
    clone.model = book.model;
    const restored = clone.getWorksheet();
    assert.equal(restored.getColumn('alias'), restored.getColumn('code'));
    assert.equal(restored.addRow({ code: 9 }).getCell(2).value, 9);
    const copy = (await new Workbook().xlsx.load(await clone.xlsx.writeBuffer())).getWorksheet();
    assert.equal(copy.getColumn(2).hidden, true);
    assert.equal(copy.getCell('B2').value, 8);
    assert.equal(copy.getCell('B3').value, 9);
    assert.equal(copy.getColumnKey('code'), undefined);
  }
});

test('column replacement respects changed bindings and defers resets until validation succeeds', () => {
  const sheet = new Workbook().addWorksheet('Keys');
  sheet.columns = [
    { key: 'old', header: 'Original', width: 21, hidden: true, style: { numFmt: '0%' } },
    { key: 'deleted', header: 'Second' },
    { key: 'target' },
  ];
  const [first, second, target] = sheet.columns;
  sheet.setColumnKey('old', target);
  sheet.setColumnKey('kept', first);
  sheet.deleteColumnKey('deleted');
  assert.throws(() => sheet.spliceColumns(1, 2, ['ok'], ['valid', NaN]), TypeError);
  assert.equal(sheet.getColumn(1), first);
  assert.equal(first.key, 'old');
  assert.equal(first.width, 21);
  assert.equal(first.numFmt, '0%');
  assert.equal(sheet.getCell('A1').value, 'Original');
  assert.equal(second.key, 'deleted');
  sheet.spliceColumns(1, 2, ['new'], ['second']);
  assert.equal(sheet.getColumnKey('deleted'), undefined);
  assert.equal(sheet.getColumnKey('old'), target);
  assert.equal(sheet.getColumnKey('kept'), first);
  assert.equal(sheet.addRow({ old: 1, kept: 2 }).getCell(1).value, 2);
});

test('equal column replacement preserves the later column handles and their keys', () => {
  const sheet = groupedSheet();
  const later = sheet.getColumn(6);
  later.key = 'stockKey';
  later.width = 17;
  const body = sheet.getCell('F5');
  sheet.spliceColumns(1, 1, ['first']);
  assert.equal(sheet.getColumn('stockKey'), later);
  assert.equal(sheet.getCell('F5'), body);
  later.width = 22;
  assert.equal(sheet.getColumn(6).width, 22);
  checkGroups(sheet);
});

test('row deletion and replacement move intact merged titles by the net change', async () => {
  for (const [remove, insert] of [
    [1, 0],
    [2, 1],
    [1, 2],
    [2, 4],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Report');
    sheet.mergeCells('A1:B1');
    sheet.getCell('A1').value = 'fixed';
    sheet.getCell('B2').value = 'old';
    const title = sheet.getCell('C4');
    title.value = 'Title';
    title.font = { bold: true };
    title.note = 'kept';
    title.name = 'Heading';
    sheet.mergeCells('C4:D5');
    const shared = sheet.getCell('D4').style;
    sheet.getCell('D5').style = { numFmt: '0.00' };
    sheet.mergeCellsWithoutStyle('B7:C7');
    sheet.getCell('C7').font = { italic: true };
    sheet.getCell('B7').value = 'Footer';
    const rows = Array.from({ length: insert }, (_, i) => [i, 'new', 'free']);
    sheet.spliceRows(2, remove, ...rows);
    const top = 4 + insert - remove;
    const end = top + 3;
    assert.deepEqual(sheet.model.merges, ['A1:B1', `C${top}:D${top + 1}`, `B${end}:C${end}`]);
    assert.equal(sheet.getCell('B1').value, 'fixed');
    for (let i = 0; i < insert; i++) {
      assert.equal(sheet.getCell(2 + i, 3).value, 'free');
      assert.equal(sheet.getCell(2 + i, 3).isMerged, false);
    }
    assert.equal(sheet.getCell(top, 4).style, shared);
    assert.equal(sheet.getCell(top + 1, 4).numFmt, '0.00');
    assert.equal(sheet.getCell(top, 3).note, 'kept');
    assert.equal(sheet.getCell(end, 3).font.italic, true);
    assert.equal(sheet.getCell(end, 3).value, 'Footer');
    assert.deepEqual(sheet.getCell(top, 3).names, ['Heading']);
    sheet.getCell(top + 1, 3).value = 'edited';
    assert.equal(title.value, 'Title');
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(copy.getCell(top + 1, 4).master.address, 'C' + top);
    assert.equal(copy.getCell(top + 1, 4).value, 'edited');
    assert.equal(copy.getCell(top, 3).font.bold, true);
    assert.equal(copy.getCell(end, 3).master.address, 'B' + end);
    assert.deepEqual(copy.getCell(top, 3).names, ['Heading']);
    sheet.unMergeCells('C' + top);
    assert.equal(sheet.getCell(top + 1, 4).value, null);
  }
});

test('moving intact merges up leaves gaps unallocated and failed replacements leave handles untouched', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const title = sheet.getCell('C4');
  title.value = 'Title';
  sheet.mergeCells('C4:XFD1048576');
  const follower = sheet.getCell('D5');
  book.definedNames.add('Data!C4', 'Heading');
  assert.throws(() => sheet.spliceRows(2, 2, ['bad'], [], [1]), RangeError);
  assert.throws(() => sheet.spliceRows(1, 3, [NaN]), TypeError);
  assert.throws(() => sheet.spliceRows(5, 0, [, , , 'hidden']), RangeError);
  assert.throws(() => sheet.spliceRows(5, 1, [, , , 'hidden']), /merged cells/);
  assert.equal(sheet.getCell('C4'), title);
  assert.equal(follower.master, title);
  assert.deepEqual(sheet.getCell('C4').names, ['Heading']);
  assert.equal(sheet.findRow(1), undefined);
  sheet.spliceRows(1, 3);
  assert.equal(sheet.rowCount, 1048573);
  assert.equal(storedRow(sheet, 500000), undefined);
  assert.equal(sheet.getCell('XFD1048573').master.address, 'C1');
  assert.equal(sheet.getCell('D2').value, 'Title');
  assert.deepEqual(sheet.getCell('C1').names, ['Heading']);
  assert.equal(sheet.findRow(1048576), undefined);
});

test('worksheet column splices move merged titles, styles and names as one rectangle', async () => {
  for (const [remove, insert] of [
    [0, 1],
    [1, 0],
    [2, 1],
    [1, 3],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Report');
    sheet.mergeCells('A1:A2');
    sheet.getCell('A1').value = 'fixed';
    sheet.getColumn(4).key = 'title';
    const title = sheet.getCell('D4');
    title.value = 'Title';
    title.font = { bold: true };
    title.note = 'kept';
    title.name = 'Heading';
    sheet.mergeCells('D4:G5');
    const shared = sheet.getCell('E4').style;
    sheet.getCell('G5').style = { numFmt: '0.00' };
    sheet.mergeCellsWithoutStyle('I4:J4');
    sheet.getCell('I4').value = 'other';
    sheet.getCell('J4').font = { italic: true };
    sheet.spliceColumns(2, remove, ...Array.from({ length: insert }, () => [, , 'added', 'free']));
    const left = 4 + insert - remove;
    assert.equal(sheet.getCell('A2').value, 'fixed');
    assert.equal(sheet.getColumn('title').number, left);
    for (let i = 0; i < insert; i++) {
      assert.equal(sheet.getCell(4, 2 + i).value, 'free');
      assert.equal(sheet.getCell(4, 2 + i).isMerged, false);
    }
    const master = sheet.getCell(4, left);
    assert.equal(master.value, 'Title');
    assert.equal(master.note, 'kept');
    assert.deepEqual(master.names, ['Heading']);
    assert.equal(sheet.getCell(4, left + 1).style, shared);
    assert.equal(sheet.getCell(5, left + 3).numFmt, '0.00');
    assert.equal(sheet.getCell(4, left + 6).font.italic, true);
    assert.equal(sheet.getCell(4, left + 6).value, 'other');
    sheet.getCell(4, left + 2).value = 'edited';
    assert.equal(master.value, 'edited');
    assert.equal(title.value, 'Title');
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(copy.getCell(5, left + 3).master.address, master.address);
    assert.equal(copy.getCell(5, left + 3).value, 'edited');
    assert.equal(copy.getCell(4, left).font.bold, true);
    assert.equal(copy.getCell(4, left + 6).value, 'other');
    assert.deepEqual(copy.getCell(4, left).names, ['Heading']);
    sheet.unMergeCells(master.address);
    assert.equal(sheet.getCell(5, left + 3).value, null);
  }
});

test('column splice does not clear a lazy follower at the old master position', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('C1').value = 'wide';
  sheet.mergeCells('C1:XFD1048576');
  const before = sheet.getCell('C1');
  assert.equal(storedRow(sheet, 1048576), undefined);
  assert.throws(() => sheet.spliceColumns(1, 0, ['new']), RangeError);
  assert.equal(storedRow(sheet, 1048576), undefined);
  assert.equal(sheet.getCell('XFD1048576').master, before);
  assert.throws(() => sheet.spliceColumns(1, 0, ['new']), RangeError);
  assert.throws(() => sheet.spliceColumns(4, 1, ['hidden']), /merged cells/);
  assert.throws(() => sheet.getRow(1).splice(1, 1), /merge/i);
  assert.equal(sheet.getCell('C1'), before);
  sheet.spliceColumns(1, 1);
  assert.equal(sheet.getCell('C1').master.address, 'B1');
  assert.equal(sheet.getCell('C1').value, 'wide');
  assert.equal(storedRow(sheet, 500000), undefined);
  assert.equal(sheet.getCell('XFC1048576').master.address, 'B1');
  assert.equal(sheet.getCell('XFD1048576').isMerged, false);
  sheet.spliceColumns(1, 0, ['new']);
  assert.equal(sheet.getCell('XFD1048576').master.address, 'C1');
  assert.equal(sheet.getCell('XFD1048576').value, 'wide');
  assert.equal(storedRow(sheet, 500000), undefined);
});

test('late column splice failures keep original merge, cells, keys and ranges', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getColumn(3).key = 'title';
  const title = sheet.getCell('C4');
  title.value = 'original';
  sheet.mergeCells('C4:D5');
  const follower = sheet.getCell('D5');
  book.definedNames.add('Data!XFD5', 'Edge');
  assert.throws(() => sheet.spliceColumns(1, 0, [1, 2, 3, 4, NaN]), TypeError);
  assert.throws(() => sheet.spliceColumns(1, 0, ['new']), RangeError);
  assert.equal(sheet.findRow(1), undefined);
  assert.equal(sheet.getColumn('title').number, 3);
  assert.equal(sheet.getCell('C4'), title);
  assert.equal(follower.master, title);
  assert.deepEqual(sheet.model.merges, ['C4:D5']);
  assert.deepEqual(book.definedNames.getRanges('Edge').ranges, ['Data!$XFD$5']);
});

test('plain row splices reuse position heights and keep row handles at their positions', async () => {
  for (const [remove, insert] of [
    [0, 2],
    [1, 2],
    [2, 2],
    [2, 1],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Rows');
    for (const height of [11, 22, 33, 44]) {
      const row = sheet.addRow([height]);
      row.height = height;
      row.font = { bold: true };
    }
    const former = sheet.getRow(2);
    const added = Array.from({ length: insert }, (_, i) => ['added' + i]);
    sheet.spliceRows(2, remove, ...added);
    const expected = [11, ...[22, 33].slice(0, insert), ...[22, 33, 44].slice(remove)];
    assert.deepEqual(
      sheet.getRows(1, expected.length).map((r) => r.height),
      expected,
    );
    assert.equal(sheet.getRow(2).font?.bold, undefined);
    assert.equal(sheet.getRow(2), former);
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.deepEqual(
      copy.getRows(1, expected.length).map((r) => r.height),
      expected,
    );
    sheet.getRow(2).height = 50;
    assert.equal(former.height, 50);
    assert.equal(sheet.getRow(2 + insert).height, [22, 33, 44][remove]);
  }
});

test('row height fallback respects sparse gaps, explicit style sources and duplication', () => {
  const sheet = new Workbook().addWorksheet('Rows');
  sheet.getRow(3).height = 33;
  sheet.getRow(5).height = 55;
  const rows = sheet.insertRows(3, [[1], [2], [3]], 'i');
  assert.deepEqual(
    rows.map((row) => row.height),
    [33, undefined, 55],
  );
  assert.equal(sheet.findRow(2), undefined);
  sheet.getRow(2);
  assert.equal(sheet.insertRow(3, ['from blank'], 'i').height, undefined);
  const next = sheet.insertRow(4, ['plain']);
  assert.equal(next.height, 33);
  sheet.getRow(3).height = 18;
  sheet.duplicateRow(3, 1, false);
  assert.equal(sheet.getRow(4).height, 18);
  assert.equal(sheet.getRow(5).height, 33);
  const last = sheet.lastRow.number;
  assert.throws(() => sheet.spliceRows(last, 1, [NaN]), TypeError);
  assert.equal(sheet.getRow(last).height, 55);
  sheet.spliceRows(last, 2, ['past end']);
  assert.equal(sheet.getRow(last).height, undefined);
});

test('a row splice moves intact horizontal merges only on the selected row', async () => {
  for (const [remove, insert] of [
    [1, 0],
    [0, 1],
    [1, 2],
    [2, 1],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Data');
    sheet.getColumn(4).key = 'fixed';
    sheet.getCell('D1').value = 'Other';
    sheet.mergeCells('D1:F2');
    const unrelated = sheet.getCell('F2');
    const row = sheet.getRow(3);
    const title = row.getCell(4);
    title.value = 'Title';
    title.font = { bold: true };
    title.note = 'keep';
    title.name = 'Coordinate';
    sheet.mergeCells('D3:F3');
    const shared = row.getCell(5).style;
    row.getCell(7).value = 'last';
    sheet.mergeCellsWithoutStyle('I3:J3');
    row.getCell(9).value = 'secondary';
    row.getCell(10).font = { italic: true };
    row.splice(2, remove, ...Array(insert).fill('new'));
    const first = 4 + insert - remove;
    assert.equal(sheet.getRow(3), row);
    assert.equal(sheet.getCell('F2'), unrelated);
    assert.equal(sheet.getColumn('fixed').number, 4);
    assert.equal(row.getCell(first + 1).style, shared);
    assert.equal(row.getCell(first + 6).font.italic, true);
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    for (const grid of [sheet, copy]) {
      assert.equal(grid.getCell('F2').master.address, 'D1');
      assert.equal(grid.getCell('F2').value, 'Other');
      assert.deepEqual(grid.getCell('D3').names, ['Coordinate']);
      const master = grid.getCell(3, first);
      assert.equal(master.value, 'Title');
      assert.equal(master.note, 'keep');
      assert.equal(master.font.bold, true);
      assert.equal(grid.getCell(3, first + 2).master, master);
      assert.equal(grid.getCell(3, first + 3).value, 'last');
      assert.equal(grid.getCell(3, first + 6).value, 'secondary');
      assert.equal(grid.getCell(3, first + 6).master, grid.getCell(3, first + 5));
    }
    row.getCell(first + 2).value = 'edited';
    assert.equal(row.getCell(first).value, 'edited');
    assert.equal(title.value, 'Title');
    sheet.unMergeCells(row.getCell(first).address);
    assert.equal(row.getCell(first + 2).value, null);
  }
});

test('row splice validates the full sparse rectangle and preserves handles on failure', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('D4').value = 'wide';
  sheet.mergeCells('D4:XFD4');
  const row = sheet.getRow(4);
  const title = row.getCell(4);
  assert.throws(() => row.splice(1, 0, 'new'), RangeError);
  assert.throws(() => row.splice(2, 2, NaN), TypeError);
  assert.throws(() => row.splice(5, 1, 'hidden'), /merged cells D4:XFD4/);
  assert.equal(row.getCell(4), title);
  assert.equal(row.storedCell(16384), undefined);
  row.splice(1, 1);
  assert.equal(row.storedCell(4), undefined);
  assert.equal(row.getCell(4).master.address, 'C4');
  assert.equal(row.getCell(16383).value, 'wide');
  assert.equal(row.getCell(16384).isMerged, false);
  row.splice(1, 0, 'restored');
  assert.equal(row.getCell(16384).master.address, 'D4');
});

test('row splice refuses to separate a multi-row merge or update one through a detached row', () => {
  const sheet = new Workbook().addWorksheet();
  const detached = sheet.addRow(['old']);
  sheet.spliceRows(1, 1);
  sheet.addRow(['new']);
  sheet.getCell('D1').value = 'Title';
  sheet.mergeCells('D1:E1');
  assert.throws(() => detached.splice(1, 1), /detach/i);
  sheet.mergeCells('G1:H2');
  for (const row of [1, 2]) assert.throws(() => sheet.getRow(row).splice(2, 0, 'split'), /merge/i);
  assert.equal(sheet.getCell('E1').master.address, 'D1');
  assert.equal(sheet.getCell('H2').master.address, 'G1');
  assert.equal(sheet.getCell('E1').value, 'Title');
});
