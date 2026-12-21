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
test('grid edits protect merged ranges and grouped formulas from broken references', () => {
  const s = fixture();
  s.mergeCells('B8:C9');
  assert.throws(() => s.spliceRows(8, 1));
  assert.throws(() => s.getRow(8).splice(1, 0, 2));
  s.unMergeCells('B8');
  s.fillFormula('A11:B12', 'C2');
  assert.throws(() => s.insertRow(12, []));
  assert.throws(() => s.spliceColumns(1, 1));
  assert.equal(s.getCell('B12').formula, 'D3');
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
