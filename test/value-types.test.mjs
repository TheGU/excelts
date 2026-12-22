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
test('rich strings keep live runs and deduplicate separately from plain text', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rich = {
    richText: [
      { text: ' A&', font: { bold: true, color: { argb: 'FF112233' } } },
      { text: '李_x0041_' },
    ],
  };
  sheet.addRow([rich, rich, ' A&李_x0041_']);
  const first = sheet.getCell('A1');
  assert.equal(first.value, rich);
  assert.equal(sheet.getCell('B1').value, rich);
  rich.richText[0].font.italic = true;
  assert.equal(first.value.richText[0].font.italic, true);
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

test('live rich text follows its cell through moves and merges while models stay detached', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const label = {
    richText: [{ text: 'One', font: { color: { argb: 'FF112233' } } }, { text: ' two' }],
  };
  sheet.getCell('A1').value = label;
  sheet.mergeCells('A1:B2');
  const model = sheet.getCell('A1').model;
  sheet.getCell('B2').value.richText[0].text = 'One & <two>';
  label.richText[0].font.color.argb = 'FF336699';
  label.richText.push({ text: '!' });
  sheet.insertRow(1, ['Title']);
  const master = sheet.getCell('A2');
  assert.equal(master.value, label);
  assert.equal(sheet.getCell('B3').text, 'One & <two> two!');
  assert.equal(master.html, 'One &amp; &lt;two&gt; two!');
  assert.equal(master.toCsvString(), '"One & <two> two!"');
  assert.equal(model.value.richText[0].text, 'One');
  const detached = sheet.getCell('D1');
  detached.model = { ...model, address: 'D1' };
  detached.value.richText[0].text = 'New';
  assert.equal(model.value.richText[0].text, 'One');
  assert.equal(master.model.value.richText[0].font.color.argb, 'FF336699');
  assert.equal(detached.text, 'New two');
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.deepEqual(copy.getCell('A2').value, label);
  assert.equal(copy.getCell('D1').text, 'New two');
});

test('imported rich text shares an editable copy per shared string and stays local to the load', async () => {
  const book = new Workbook();
  const label = { richText: [{ text: 'Start', font: { bold: true } }, { text: ' here' }] };
  book.addWorksheet('First').addRow([label, structuredClone(label)]);
  book.addWorksheet('Second').addRow([label]);
  for (const useSharedStrings of [true, false]) {
    const bytes = await book.xlsx.writeBuffer({ useSharedStrings });
    const loaded = await new Workbook().xlsx.load(bytes);
    const independent = await new Workbook().xlsx.load(bytes);
    const first = loaded.getWorksheet(1).getCell('A1');
    const other = loaded.getWorksheet(2).getCell('A1');
    const same = loaded.getWorksheet(1).getCell('B1');
    assert.equal(first.value === same.value, useSharedStrings);
    first.value.richText[0].text = 'Changed';
    assert.equal(other.text, useSharedStrings ? 'Changed here' : 'Start here');
    assert.equal(independent.getWorksheet().getCell('A1').text, 'Start here');
    const roundtrip = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
    assert.equal(roundtrip.getWorksheet(2).getCell('A1').text, other.text);
    assert.equal(roundtrip.getWorksheet().getCell('A1').text, 'Changed here');
  }
});

test('invalid rich text edits fail capture and can be repaired without overwriting stored values', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const label = { richText: [{ text: 'Initial', font: { size: 12 } }] };
  const cell = sheet.getCell('B1');
  cell.value = label;
  label.richText[0].font.size = -1;
  assert.throws(() => cell.model, RangeError);
  assert.throws(() => sheet.spliceColumns(1, 0, ['id']), RangeError);
  assert.equal(sheet.getCell('B1'), cell);
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  await assert.rejects(book.csv.writeBuffer(), RangeError);
  label.richText[0].font.size = 14;
  label.richText.push({ text: 'z'.repeat(32767) });
  await assert.rejects(book.xlsx.writeBuffer({ useSharedStrings: false }), RangeError);
  label.richText.pop();
  label.richText[0].text = 'Repaired';
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(loaded.getWorksheet().getCell('B1').text, 'Repaired');
});

test('streaming rich strings capture each committed row independently', async () => {
  for (const useSharedStrings of [true, false]) {
    const writer = new ExcelTS.stream.xlsx.WorkbookWriter({ useSharedStrings });
    const sheet = writer.addWorksheet();
    const label = { richText: [{ text: 'Before', font: { bold: true } }, { text: ' commit' }] };
    const row = sheet.addRow([label]);
    assert.equal(row.getCell(1).value, label);
    row.commit();
    label.richText[0].text = 'After';
    label.richText[0].font.italic = true;
    sheet.addRow([label]).commit();
    label.richText[0].text = 'Too late';
    await writer.commit();
    const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
    assert.equal(copy.getCell('A1').text, 'Before commit');
    assert.equal(copy.getCell('A1').value.richText[0].font.italic, undefined);
    assert.equal(copy.getCell('A2').text, 'After commit');
    assert.equal(copy.getCell('A2').value.richText[0].font.italic, true);
  }
});

test('live rich text cannot publish an invalid run to the streaming string registry', async () => {
  const writer = new ExcelTS.stream.xlsx.WorkbookWriter({ useSharedStrings: true });
  const row = writer
    .addWorksheet()
    .addRow([{ richText: [{ text: 'Before', font: { color: { argb: 'FF000099' } } }] }]);
  row.getCell(1).value.richText[0].font.color.argb = 'not-a-color';
  assert.throws(() => row.commit(), RangeError);
  assert.equal(writer.sharedStrings.count, 0);
  await assert.rejects(writer.commit(), RangeError);
  assert.equal(writer.stream.read().length, 0);
});

test('assigned and cached errors share edits while model snapshots and separate loads stay independent', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const error = { error: '#N/A' };
  const a = sheet.getCell('A1');
  const b = sheet.getCell('B1');
  a.value = error;
  b.value = { formula: 'NA()', result: error };
  sheet.mergeCells('A1:A2');
  assert.equal(a.value, error);
  assert.equal(b.value.result, error);
  assert.equal(b.result, error);
  const model = book.model;
  sheet.getCell('A2').value.error = '#REF!';
  assert.equal(a.text, '#REF!');
  assert.equal(b.text, '#REF!');
  assert.equal(b.toCsvString(), '#REF!');
  const restored = new Workbook();
  restored.model = model;
  assert.equal(restored.getWorksheet().getCell('A1').text, '#N/A');
  restored.getWorksheet().getCell('B1').result.error = '#NAME?';
  assert.equal(b.result.error, '#REF!');
  const bytes = await book.xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes);
  const loaded = copy.getWorksheet();
  assert.equal(loaded.getCell('A1').text, '#REF!');
  loaded.getCell('A1').value.error = '#N/A';
  assert.equal(loaded.getCell('B1').result.error, '#REF!');
  loaded.getCell('B1').result.error = '#NUM!';
  const again = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(again.getWorksheet().getCell('A1').text, '#N/A');
  assert.equal(again.getWorksheet().getCell('B1').text, '#NUM!');
  assert.equal((await new Workbook().xlsx.load(bytes)).getWorksheet().getCell('B1').text, '#REF!');
});

test('direct and cached live error edits must validate before capture and can be repaired', async () => {
  for (const cached of [false, true]) {
    const book = new Workbook();
    const cell = book.addWorksheet().getCell('A1');
    const error = { error: '#N/A' };
    cell.value = cached ? { formula: 'NA()', result: error } : error;
    error.error = '#OTHER!';
    assert.throws(() => cell.model, /Unknown Excel error/);
    await assert.rejects(book.xlsx.writeBuffer(), /Unknown Excel error/);
    await assert.rejects(book.csv.writeBuffer(), /Unknown Excel error/);
    error.error = '#VALUE!';
    const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.equal(copy.getWorksheet().getCell('A1').text, '#VALUE!');
  }
});

test('bulk error assignments keep identity without exposing partially validated rows', () => {
  const sheet = new Workbook().addWorksheet();
  const error = { error: '#N/A' };
  sheet.getColumn(1).values = [error, { formula: 'NA()', result: error }];
  sheet.fillFormula('B1:B2', 'NA()', [error, error]);
  assert.throws(() => {
    sheet.getColumn(1).values = [1, { error: 'invalid' }];
  });
  assert.throws(() => sheet.fillFormula('B1:B2', 'NA()', [1, { error: 'invalid' }]));
  error.error = '#VALUE!';
  for (const address of ['A1', 'A2', 'B1', 'B2'])
    assert.equal(sheet.getCell(address).text, '#VALUE!');
  const frozen = Object.freeze({ error: '#NUM!' });
  sheet.getCell('D1').value = frozen;
  assert.equal(sheet.getCell('D1').value, frozen);
});

test('invalid cached errors prevent stream row commit and committed rows keep their codes', async () => {
  const writer = new ExcelTS.stream.xlsx.WorkbookWriter();
  const error = { error: '#N/A' };
  const row = writer.addWorksheet().addRow([{ formula: 'NA()', result: error }]);
  error.error = 'invalid';
  assert.throws(() => row.commit(), /Unknown Excel error/);
  await assert.rejects(writer.commit(), /Unknown Excel error/);
  assert.equal(writer.stream.read().length, 0);
  const valid = new ExcelTS.stream.xlsx.WorkbookWriter();
  error.error = '#REF!';
  valid
    .addWorksheet()
    .addRow([error, { formula: 'NA()', result: error }])
    .commit();
  error.error = '#N/A';
  await valid.commit();
  const copy = await new Workbook().xlsx.load(valid.stream.read());
  assert.equal(copy.getWorksheet().getCell('A1').text, '#REF!');
  assert.equal(copy.getWorksheet().getCell('B1').result.error, '#REF!');
});
