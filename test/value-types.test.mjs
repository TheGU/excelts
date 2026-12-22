import assert from 'node:assert/strict';
import test from 'node:test';
import ExcelTS, { Workbook, ValueType, FormulaType, ErrorValue } from 'excelts';
import { unzipSync, strFromU8 } from 'fflate';
test('runtime type constants and cell accessors cover primitives, formulas and merged cells', () => {
  assert.equal(ExcelTS.ValueType, ValueType);
  const sheet = new Workbook().addWorksheet();
  const cell = sheet.getCell('AA2');
  assert.equal(cell.$col$row, '$AA$2');
  for (const [value, type, text] of [
    [null, 0, ''],
    [4, 2, '4'],
    ['Hi', 3, 'Hi'],
    [false, 9, 'false'],
    [{ error: '#N/A' }, 10, '#N/A'],
    [{ text: 'Web', hyperlink: 'https://example.org' }, 5, 'Web'],
  ]) {
    cell.value = value;
    assert.equal(cell.type, type);
    assert.equal(cell.text, text);
    assert.equal(cell.toString(), text);
    assert.equal(cell.isHyperlink, type === 5);
  }
  cell.value = { formula: '1+1', result: 2 };
  assert.equal(cell.type, ValueType.Formula);
  assert.equal(cell.effectiveType, ValueType.Number);
  assert.equal(cell.formulaType, FormulaType.Master);
  sheet.mergeCells('AA2:AC3');
  const follower = sheet.getCell('AB3');
  assert.equal(follower.type, ValueType.Merge);
  assert.ok(follower.isMergedTo(cell));
  assert.equal(cell.isMergedTo(cell), false);
  assert.equal(follower.text, '2');
  assert.equal(follower.toCsvString(), '');
});
test('all Excel error codes survive as cells and cached results, invalid assignments roll back', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  for (const error of Object.values(ErrorValue))
    sheet.addRow([{ error }, { formula: 'NA()', result: { error } }]);
  const cell = sheet.getCell('A1');
  assert.throws(() => {
    cell.value = { error: '#PRIVATE!' };
  });
  assert.equal(cell.text, '#N/A');
  const loaded = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  for (const [index, error] of Object.values(ErrorValue).entries()) {
    assert.deepEqual(loaded.getCell(index + 1, 1).value, { error });
    assert.deepEqual(loaded.getCell(index + 1, 2).result, { error });
  }
});
test('rich strings preserve runs and formatting, are immutable and deduplicate separately from plain text', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rich = {
    richText: [
      { text: ' A&', font: { bold: true, color: { argb: 'FF112233' } } },
      { text: '李_x0041_' },
    ],
  };
  sheet.addRow([rich, rich, ' A&李_x0041_']);
  rich.richText[0].font.bold = false;
  assert.equal(sheet.getCell('A1').value.richText[0].font.bold, true);
  assert.equal(sheet.getCell('A1').type, ValueType.RichText);
  assert.equal(sheet.getCell('A1').text, sheet.getCell('C1').text);
  const bytes = await book.xlsx.writeBuffer();
  const sst = strFromU8(unzipSync(bytes)['xl/sharedStrings.xml']);
  assert.match(sst, /uniqueCount="2"/);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.deepEqual(copy.getCell('A1').value, sheet.getCell('A1').value);
  assert.equal(copy.getCell('C1').type, ValueType.String);
  assert.throws(() => {
    copy.getCell('A1').value = {
      richText: [{ text: 'a'.repeat(20000) }, { text: 'b'.repeat(20000) }],
    };
  });
});

test('undefined clears values without removing cell metadata or changing merge ownership', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Clear');
  const cell = sheet.getCell('A1');
  cell.value = { formula: '1+1', result: 2 };
  cell.font = { bold: true };
  cell.note = 'keep me';
  cell.value = undefined;
  assert.equal(cell.value, null);
  assert.equal(cell.type, ValueType.Null);
  assert.equal(cell.effectiveType, ValueType.Null);
  assert.equal(cell.formula, undefined);
  assert.equal(cell.result, undefined);
  assert.deepEqual([cell.text, cell.html, cell.toString(), cell.toCsvString()], ['', '', '', '']);
  assert.equal(cell.model.type, ValueType.Null);
  sheet.mergeCells('B2:C2');
  const master = sheet.getCell('B2'),
    follower = sheet.getCell('C2');
  master.value = { text: 'URL', hyperlink: 'https://example.org' };
  follower.value = undefined;
  assert.equal(follower.master, master);
  assert.equal(follower.type, ValueType.Merge);
  assert.equal(master.hyperlink, undefined);
  assert.equal(master.value, null);
  const restored = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const tab of [sheet, restored.getWorksheet()]) {
    assert.equal(tab.getCell('A1').value, null);
    assert.equal(tab.getCell('A1').note, 'keep me');
    assert.equal(tab.getCell('A1').font.bold, true);
    assert.equal(tab.getCell('C2').master, tab.getCell('B2'));
    assert.equal(tab.getCell('C2').text, '');
    // Clearing B2 leaves C2 with type Merge, which ExcelJS counts.
    assert.equal(tab.getRow(2).actualCellCount, 1);
    assert.deepEqual(tab.getRow(2).dimensions, { min: 3, max: 3 });
  }
});

test('attribute whitespace in link tooltips survives XML normalization in both writers', async () => {
  const tooltip = 'Line 1\nLine 2\tValue\rEnd';
  for (const streaming of [false, true]) {
    const book = streaming ? new ExcelTS.stream.xlsx.WorkbookWriter() : new Workbook();
    const sheet = book.addWorksheet();
    sheet.getCell('A1').value = { text: 'Web', hyperlink: 'https://example.org/report', tooltip };
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.ok(xml.includes('tooltip="Line 1&#10;Line 2&#9;Value&#13;End"'));
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet().getCell('A1').value.tooltip, tooltip);
  }
});
