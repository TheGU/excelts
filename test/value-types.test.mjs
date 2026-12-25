import assert from 'node:assert/strict';
import test from 'node:test';
import ExcelTS, { Workbook, ValueType, FormulaType, ErrorValue } from 'excelts';
import { Readable } from 'node:stream';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';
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
    cell.value = { error: 'PRIVATE!' };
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
    error.error = 'OTHER!';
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

function linkedLabels() {
  const font = { bold: true, color: { argb: 'FF112233' } };
  const run = { text: 'Hello', font };
  const label = { richText: [run, { text: '!' }] };
  return [
    label,
    label,
    { richText: label.richText },
    { richText: [run, { text: '?' }] },
    structuredClone(label),
  ];
}

test('row, worksheet and workbook copies keep rich labels, arrays, runs and fonts independently linked', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Labels');
  const labels = linkedLabels();
  const row = sheet.addRow(labels);
  row.getCell(5).font = labels[0].richText[0].font;
  for (const scope of ['row', 'sheet', 'book']) {
    const model = structuredClone({ row, sheet, book }[scope].model);
    const tab = scope === 'book' ? model.worksheets[0] : model;
    const cells = (scope === 'row' ? model : tab.rows[0]).cells;
    const [a, b, c, d, e] = cells.map((cell) => cell.value);
    assert.equal(a, b);
    assert.notEqual(a, c);
    assert.equal(a.richText, c.richText);
    assert.notEqual(a.richText, d.richText);
    assert.equal(a.richText[0], d.richText[0]);
    assert.equal(a.richText[0].font, cells[4].style.font);
    assert.notEqual(a.richText[0].font, e.richText[0].font);
    const copy = new Workbook();
    if (scope === 'book') copy.model = model;
    else if (scope === 'sheet') copy.addWorksheet('Labels').model = model;
    else copy.addWorksheet('Labels').getRow(1).model = model;
    const target = copy.getWorksheet().getRow(1);
    const [x, y, z, w, v] = [1, 2, 3, 4, 5].map((n) => target.getCell(n));
    assert.equal(x.type, ValueType.RichText);
    assert.equal(x.value, y.value);
    assert.notEqual(x.value, z.value);
    assert.equal(x.value.richText, z.value.richText);
    assert.equal(x.value.richText[0], w.value.richText[0]);
    x.value.richText[0].text = 'Bye';
    x.value.richText.push({ text: '~' });
    x.value.richText[0].font.italic = true;
    assert.deepEqual(
      [x, y, z, w, v].map((cell) => cell.text),
      ['Bye!~', 'Bye!~', 'Bye!~', 'Bye?', 'Hello!'],
    );
    assert.equal(v.font.italic, true);
    assert.equal(v.value.richText[0].font.italic, undefined);
    assert.deepEqual(a, labels[4]);
    assert.deepEqual(labels[0], labels[4]);
    const next = target.model.cells;
    assert.equal(next[0].value, next[1].value);
    assert.equal(next[0].value.richText[0].font, next[4].style.font);
    const read = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    assert.equal(read.getWorksheet().getCell('D1').text, 'Bye?');
    assert.equal(read.getWorksheet().getCell('E1').font.italic, true);
    y.value = structuredClone(y.value);
    x.value.richText[0].text = 'New';
    assert.equal(y.text, 'Bye!~');
    assert.equal(w.text, 'New?');
    z.value.richText = [{ text: 'Replaced' }];
    assert.equal(x.text, 'New!~');
    assert.equal(z.text, 'Replaced');
  }
});

test('shared string links survive a model copy without opening the source and inline labels stay independent', async () => {
  const book = new Workbook();
  const [label] = linkedLabels();
  book.addWorksheet('First').addRow([label]);
  book.addWorksheet('Other').addRow([structuredClone(label)]);
  for (const useSharedStrings of [true, false]) {
    const bytes = await book.xlsx.writeBuffer({ useSharedStrings });
    const source = await new Workbook().xlsx.load(bytes);
    const copy = new Workbook();
    copy.model = source.model;
    const first = copy.getWorksheet('First').getCell('A1');
    const second = copy.getWorksheet('Other').getCell('A1');
    assert.equal(first.value === second.value, useSharedStrings);
    first.value.richText[0].text = 'Changed';
    assert.equal(second.text, useSharedStrings ? 'Changed!' : 'Hello!');
    assert.equal(source.getWorksheet('First').getCell('A1').text, 'Hello!');
    assert.equal(source.getWorksheet('Other').getCell('A1').text, 'Hello!');
  }
});

test('a rich text font can link to earlier column styles, a later cell and another run across tabs', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Styles'),
    other = book.addWorksheet('Labels');
  const color = { argb: 'abcdef' },
    font = { color, bold: true };
  sheet.getColumn(1).font = font;
  sheet.getRow(1).font = font;
  sheet.getCell('B1').value = { richText: [{ text: 'Hello', font }] };
  other.getCell('A1').value = {
    richText: [
      { text: 'One', font },
      { text: 'Two', font: { color } },
    ],
  };
  other.getCell('A2').font = font;
  other.getCell('B2').fill = { type: 'pattern', pattern: 'solid', fgColor: color };
  const input = book.model;
  const first = input.worksheets[0],
    second = input.worksheets[1];
  assert.equal(first.cols[0].style.font, second.rows[0].cells[0].value.richText[0].font);
  assert.equal(first.rows[0].style.font, first.cols[0].style.font);
  assert.equal(first.cols[0].style.font.color.argb, 'FFABCDEF');
  book.model = input;
  const column = book.getWorksheet('Styles').getColumn(1);
  const tab = book.getWorksheet('Labels');
  const runs = tab.getCell('A1').value.richText;
  assert.equal(runs[0].font, column.font);
  assert.equal(runs[0].font, tab.getCell('A2').font);
  assert.notEqual(runs[0].font, runs[1].font);
  assert.equal(runs[0].font.color, runs[1].font.color);
  runs[0].font.color.argb = 'FF778899';
  assert.equal(tab.getCell('B2').fill.fgColor.argb, 'FF778899');
  assert.equal(book.getWorksheet('Styles').getRow(1).font.color.argb, 'FFABCDEF');
  assert.equal(first.cols[0].style.font.color.argb, 'FFABCDEF');
  assert.equal(color.argb, 'abcdef');
});

test('standalone model transfers preserve repeated runs and a font also used as the cell style', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  const font = { italic: true },
    run = { font, text: 'A' };
  cell.font = font;
  cell.value = { richText: [run, run, { text: 'B', font }] };
  const model = cell.model;
  assert.equal(model.value.richText[0], model.value.richText[1]);
  assert.equal(model.value.richText[2].font, model.style.font);
  cell.model = model;
  cell.value.richText[0].text = 'X';
  assert.equal(cell.text, 'XXB');
  assert.equal(cell.font, cell.value.richText[0].font);
  assert.equal(cell.font, cell.value.richText[2].font);
  assert.equal(model.value.richText[0].text, 'A');
  assert.equal(run.text, 'A');
});

test('rich text getters are read once per copy, with validation of every occurrence and rollback on error', () => {
  const row = new Workbook().addWorksheet().addRow([1, 2, 3]);
  let labels = 0,
    arrays = 0,
    texts = 0,
    fonts = 0;
  const font = {
    get size() {
      fonts++;
      return 11;
    },
  };
  const run = {
    get text() {
      texts++;
      return 'Shared';
    },
    font,
  };
  const runs = [run, run];
  Object.defineProperty(runs, 0, {
    get() {
      arrays++;
      return run;
    },
    enumerable: true,
  });
  const label = {
    get richText() {
      labels++;
      return runs;
    },
  };
  row.getCell(1).value = label;
  row.getCell(2).value = label;
  row.getCell(3).value = { richText: runs };
  row.getCell(3).font = font;
  labels = arrays = texts = fonts = 0;
  const model = row.model;
  assert.deepEqual([labels, arrays, texts, fonts], [1, 1, 1, 1]);
  const first = row.getCell(1);
  model.cells[0].value.richText[0].text = 'x'.repeat(16384);
  assert.throws(() => {
    row.model = model;
  }, RangeError);
  assert.equal(row.getCell(1), first);
  assert.equal(first.text, 'SharedShared');
  model.cells[0].value.richText[0].text = 'Safe';
  model.cells[2].value = { richText: [{ text: 'Last', font: { size: -1 } }] };
  assert.throws(() => {
    row.model = model;
  }, RangeError);
  assert.equal(row.getCell(1), first);
  model.cells[2].value = { richText: [{ text: 'Last' }], error: '#REF!' };
  assert.throws(() => {
    row.model = model;
  }, TypeError);
  assert.equal(row.getCell(1), first);
});

test('caller-linked model objects are detached on each assignment even with an uncolored font', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.addRow(['a', 'b', 'c']);
  const model = row.model;
  const font = { italic: true };
  const label = { richText: [{ text: 'Hello', font }] };
  model.cells[0].style.font = font;
  model.cells[1].value = model.cells[2].value = label;
  row.model = model;
  sheet.getRow(2).model = model;
  row.getCell(1).font.bold = true;
  assert.equal(row.getCell(2).value.richText[0].font.bold, true);
  assert.equal(row.getCell(2).value, row.getCell(3).value);
  assert.notEqual(row.getCell(2).value, sheet.getCell('B2').value);
  assert.equal(sheet.getCell('B2').value.richText[0].font.bold, undefined);
  assert.equal(font.bold, undefined);
});

test('direct and cached errors keep links across row, worksheet and workbook copies', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Errors');
  const error = { error: '#N/A' };
  const row = sheet.addRow([
    error,
    error,
    { formula: 'NA()', result: error },
    { formula: '1/0', result: error },
    structuredClone(error),
  ]);
  for (const scope of ['row', 'sheet', 'book']) {
    const input = structuredClone({ row, sheet, book }[scope].model);
    const tab = scope === 'book' ? input.worksheets[0] : input;
    const [a, b, c, d, e] = (scope === 'row' ? input : tab.rows[0]).cells;
    assert.equal(a.value, b.value);
    assert.equal(a.value, c.result);
    assert.equal(c.result, d.result);
    assert.notEqual(a.value, e.value);
    const copy = new Workbook();
    if (scope === 'book') copy.model = input;
    else if (scope === 'sheet') copy.addWorksheet('Errors').model = input;
    else copy.addWorksheet('Errors').getRow(1).model = input;
    const target = copy.getWorksheet().getRow(1);
    const [x, y, z, w, v] = [1, 2, 3, 4, 5].map((n) => target.getCell(n));
    assert.equal(x.value, y.value);
    assert.equal(x.value, z.result);
    assert.equal(w.value.result, z.result);
    assert.notEqual(v.value, y.value);
    x.value.error = '#DIV/0!';
    assert.equal(z.result.error, '#DIV/0!');
    z.result.error = '#VALUE!';
    assert.equal(w.text, '#VALUE!');
    w.value.result.error = '#NUM!';
    assert.equal(y.text, '#NUM!');
    assert.equal(v.text, '#N/A');
    assert.equal(a.value.error, '#N/A');
    assert.equal(error.error, '#N/A');
    const captured = target.model.cells;
    assert.equal(captured[0].value, captured[3].result);
    assert.notEqual(captured[0].value, x.value);
    const loaded = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    const saved = loaded.getWorksheet().getRow(1);
    assert.deepEqual(
      [1, 2, 3, 4, 5].map((n) => saved.getCell(n).text),
      ['#NUM!', '#NUM!', '#NUM!', '#NUM!', '#N/A'],
    );
    y.value = { error: '#NAME?' };
    x.value.error = '#REF!';
    assert.equal(y.text, '#NAME?');
    assert.equal(z.text, '#REF!');
  }
});

test('a formula result can own the first shared error across tabs, a shared formula group and a merged value', async () => {
  const book = new Workbook();
  const first = book.addWorksheet('Formulas'),
    other = book.addWorksheet('Direct');
  const error = { error: '#N/A' };
  first.fillFormula('B1:B3', 'NA()', [error, error, error]);
  other.getCell('A1').value = error;
  other.mergeCells('A1:B1');
  const model = book.model;
  const [formulas, direct] = model.worksheets;
  const records = formulas.rows.map((r) => r.cells[0]);
  assert.equal(records[0].result, records[1].result);
  assert.equal(records[2].result, direct.rows[0].cells[0].value);
  const copy = new Workbook();
  copy.model = model;
  const anchor = copy.getWorksheet('Formulas').getCell('B1');
  const follower = copy.getWorksheet('Formulas').getCell('B2');
  assert.equal(follower.value.sharedFormula, 'B1');
  assert.equal(follower.result, anchor.result);
  copy.getWorksheet('Direct').getCell('B1').value.error = '#VALUE!';
  assert.equal(follower.text, '#VALUE!');
  assert.equal(anchor.text, '#VALUE!');
  assert.equal(error.error, '#N/A');
  assert.equal(records[1].result.error, '#N/A');
  const reread = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(reread.getWorksheet('Formulas').getCell('B3').text, '#VALUE!');
});

test('a caller can link errors while separate assignments and separate XLSX cells stay independent', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.addRow([
    { formula: 'NA()', result: { error: '#N/A' } },
    { error: '#N/A' },
    { error: '#N/A' },
  ]);
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const model = loaded.getWorksheet().getRow(1).model;
  const [a, b, c] = model.cells;
  assert.notEqual(a.result, b.value);
  assert.notEqual(b.value, c.value);
  loaded.model = loaded.model;
  const imported = loaded.getWorksheet().getRow(1);
  imported.getCell(2).value.error = '#REF!';
  assert.equal(imported.getCell(1).text, '#N/A');
  assert.equal(imported.getCell(3).text, '#N/A');
  b.value = a.result;
  sheet.getRow(1).model = model;
  sheet.getRow(2).model = model;
  sheet.getCell('A1').value.result.error = '#NUM!';
  assert.equal(sheet.getCell('B1').text, '#NUM!');
  assert.equal(sheet.getCell('C1').text, '#N/A');
  assert.equal(sheet.getCell('B2').text, '#N/A');
  assert.equal(a.result.error, '#N/A');
});

test('shared error getters run once per transfer and invalid later values leave the original row intact', () => {
  const sheet = new Workbook().addWorksheet();
  let reads = 0,
    code = '#N/A';
  const error = {
    get error() {
      reads++;
      return code;
    },
  };
  const row = sheet.addRow([error, { formula: 'NA()', result: error }, error, { error: '#REF!' }]);
  reads = 0;
  const model = row.model;
  assert.equal(reads, 1);
  code = 'bad';
  assert.throws(() => row.model, /Unknown Excel error/);
  code = '#DIV/0!';
  const before = row.getCell(1);
  model.cells[0].value = model.cells[1].result = model.cells[2].value = error;
  model.cells[3].value.error = 'invalid';
  assert.throws(() => {
    row.model = model;
  }, /Unknown Excel error/);
  assert.equal(before, row.getCell(1));
  assert.equal(before.value, error);
  model.cells[3].value.error = '#REF!';
  reads = 0;
  row.model = model;
  assert.equal(reads, 1);
  assert.equal(row.getCell(1).value, row.getCell(2).result);
  assert.notEqual(row.getCell(1).value, error);
  row.getCell(1).value.error = 'invalid';
  assert.throws(() => row.getCell(2).model, /Unknown Excel error/);
  row.getCell(2).result.error = '#NAME?';
  assert.equal(row.getCell(3).text, '#NAME?');
  assert.equal(code, '#DIV/0!');
});

test('an invalid shared result cannot replace an earlier tab or bypass value shape validation', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Original');
  const error = { error: '#N/A' };
  sheet.addRow([error, { formula: 'NA()', result: error }]);
  book.addWorksheet('Other').getCell('A1').value = { formula: '1/0', result: error };
  const model = book.model;
  const linked = model.worksheets[0].rows[0].cells[0].value;
  assert.equal(linked, model.worksheets[1].rows[0].cells[0].result);
  model.worksheets[1].rows[0].cells[0].result = { error: 'invalid' };
  assert.throws(() => {
    book.model = model;
  }, /Unknown Excel error/);
  assert.equal(book.getWorksheet(), sheet);
  assert.equal(sheet.getCell('A1').value, error);
  const invalid = sheet.getRow(1).model;
  invalid.cells[0].value.richText = [{ text: 'ambiguous' }];
  assert.throws(() => {
    sheet.getRow(1).model = invalid;
  }, /single cell value/i);
  assert.equal(sheet.getCell('A1').value, error);
});

test('zero-run rich labels retain aliases, separate snapshots and editable arrays', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const label = { richText: [] };
  const row = sheet.addRow([
    label,
    label,
    { richText: label.richText },
    { richText: [{ text: 'clear' }] },
  ]);
  const first = row.getCell(1);
  assert.equal(first.type, ValueType.RichText);
  assert.equal(first.value, label);
  assert.equal(first.text, '');
  assert.equal(first.toCsvString(), '""');
  assert.equal(first.model.type, ValueType.String);
  row.getCell(4).value.richText.length = 0;
  const target = new Workbook();
  target.model = book.model;
  label.richText.push({ text: 'later' });
  assert.equal(row.getCell(3).text, 'later');
  const copy = target.getWorksheet().getRow(1);
  assert.deepEqual(copy.getCell(1).value, { richText: [] });
  assert.equal(copy.getCell(1).value, copy.getCell(2).value);
  assert.notEqual(copy.getCell(1).value, copy.getCell(3).value);
  assert.equal(copy.getCell(1).value.richText, copy.getCell(3).value.richText);
  copy.getCell(1).value.richText.push({ text: 'edited' });
  assert.equal(copy.getCell(3).text, 'edited');
  assert.deepEqual(copy.getCell(4).value, { richText: [] });
  for (const richText of [null, {}, { length: 0 }, new Array(32768), [{}]]) {
    assert.throws(() => {
      first.value = { richText };
    });
    assert.equal(first.value, label);
  }
  const saved = await new Workbook().xlsx.load(await target.xlsx.writeBuffer());
  assert.equal(saved.getWorksheet().getCell('D1').value, '');
});

test('zero runs and a single empty run stay distinct in shared and inline cells', async () => {
  for (const useSharedStrings of [true, false]) {
    for (const streaming of [true, false]) {
      const book = streaming
        ? new ExcelTS.stream.xlsx.WorkbookWriter({ useSharedStrings })
        : new Workbook();
      const sheet = book.addWorksheet();
      const label = { richText: [] },
        run = { richText: [{ text: '' }] };
      const row = sheet.addRow([label, '', run, { richText: [] }]);
      if (streaming) {
        row.commit();
        label.richText.push({ text: 'late' });
        await book.commit();
      }
      const bytes = streaming
        ? book.stream.read()
        : await book.xlsx.writeBuffer({ useSharedStrings });
      const parts = unzipSync(bytes);
      if (useSharedStrings) {
        const strings = strFromU8(parts['xl/sharedStrings.xml']);
        assert.match(strings, /count="4" uniqueCount="3"/);
        assert.doesNotMatch(strings, /<si\s*\/>|<si><\/si>/);
      } else assert.match(strFromU8(parts['xl/worksheets/sheet1.xml']), /<is(?:\s*\/>|><\/is>)/);
      const loaded = await new Workbook().xlsx.load(bytes);
      const expected = useSharedStrings ? '' : null;
      for (const copy of [
        loaded,
        await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer()),
      ]) {
        const tab = copy.getWorksheet();
        assert.equal(tab.getCell('A1').value, expected);
        assert.equal(tab.getCell('B1').value, '');
        assert.deepEqual(tab.getCell('C1').value, run);
        assert.equal(tab.getCell('D1').value, expected);
      }
    }
  }
});

test('an empty inline string container reads as null and unknown string content is ignored', async () => {
  const original = new Workbook();
  original.addWorksheet().addRow(['item', 42]);
  const parts = unzipSync(await original.xlsx.writeBuffer({ useSharedStrings: false }));
  const path = 'xl/worksheets/sheet1.xml';
  const replace = (xml) =>
    zipSync({ ...parts, [path]: strToU8(strFromU8(parts[path]).replace(/<is>.*?<\/is>/, xml)) });
  const bytes = replace('<is/>');
  const target = await new Workbook().xlsx.load(bytes);
  const before = target.getWorksheet();
  assert.equal(before.getCell('A1').value, null);
  assert.equal(before.getCell('B1').value, 42);
  const reader = new ExcelTS.stream.xlsx.WorkbookReader(Readable.from([bytes]));
  const values = [];
  for await (const sheet of reader)
    for await (const row of sheet) values.push(row.getCell(1).value, row.getCell(2).value);
  assert.deepEqual(values, [null, 42]);
  await assert.rejects(target.xlsx.load(replace('<is/><v>0</v>')), { code: 'DATA' });
  for (const [xml, value] of [
    ['<is>raw</is>', ''],
    ['<is><r/></is>', { richText: [{ text: '' }] }],
    ['<is><bad/></is>', ''],
  ])
    assert.deepEqual(
      (await new Workbook().xlsx.load(replace(xml))).getWorksheet().getCell('A1').value,
      value,
      xml,
    );
  const shared = unzipSync(await original.xlsx.writeBuffer());
  const sst = 'xl/sharedStrings.xml';
  shared[sst] = strToU8(strFromU8(shared[sst]).replace(/<si>.*?<\/si>/, '<si/>'));
  assert.equal(
    (await new Workbook().xlsx.load(zipSync(shared))).getWorksheet().getCell('A1').value,
    '',
  );
  assert.equal(target.getWorksheet(), before);
});

const extendedErrors = [
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#BLOCKED!',
  '#UNKNOWN!',
  '#BUSY!',
  '#CONNECT!',
];

test('additional Excel errors share edits across direct cells, caches and isolated model copies', async () => {
  const source = new Workbook(),
    sheet = source.addWorksheet('Errors');
  for (const error of extendedErrors) {
    const record = { error };
    const row = sheet.addRow([record, { formula: 'NA()', result: record }]);
    assert.equal(row.getCell(1).type, ValueType.Error);
    assert.equal(row.getCell(1).text, error);
    assert.equal(row.getCell(2).result, record);
  }
  const model = source.model;
  const target = new Workbook();
  target.model = model;
  const tab = target.getWorksheet();
  const error = tab.getCell('A1').value;
  assert.equal(error, tab.getCell('B1').result);
  assert.notEqual(error, sheet.getCell('A1').value);
  error.error = '#SPILL!';
  assert.equal(tab.getCell('B1').result.error, '#SPILL!');
  assert.equal(sheet.getCell('A1').text, '#GETTING_DATA');
  error.error = '#GETTING_DATA';
  const bytes = await target.xlsx.writeBuffer();
  const reader = new ExcelTS.stream.xlsx.WorkbookReader(Readable.from([bytes]));
  const rows = [];
  for await (const page of reader)
    for await (const row of page)
      rows.push([row.getCell(1).value.error, row.getCell(2).result.error]);
  assert.deepEqual(
    rows,
    extendedErrors.map((e) => [e, e]),
  );
  error.error = 'MADE_UP!';
  await assert.rejects(target.xlsx.writeBuffer(), /Unknown Excel error/);
  assert.throws(() => target.model, /Unknown Excel error/);
  assert.equal(Object.keys(ErrorValue).length, 7);
});

test('XLSX error records accept known Excel tokens and read other text as text', async () => {
  const original = new Workbook();
  original
    .addWorksheet('Report')
    .addRow([{ error: '#N/A' }, { formula: 'NA()', result: { error: '#N/A' } }]);
  const parts = unzipSync(await original.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml',
    xml = strFromU8(parts[path]);
  const file = (first, second) =>
    zipSync({ ...parts, [path]: strToU8(xml.replace('#N/A', first).replace('#N/A', second)) });
  const target = await new Workbook().xlsx.load(file('#SPILL!', '#CALC!'));
  const before = target.getWorksheet();
  assert.equal(before.getCell('A1').value.error, '#SPILL!');
  assert.equal(before.getCell('B1').result.error, '#CALC!');
  const read = async (first, second) =>
    (await new Workbook().xlsx.load(file(first, second))).getWorksheet();
  for (const text of ['SPILL!', ' #CALC!', 'CALC!', 'OTHER']) {
    assert.equal((await read(text, '#CALC!')).getCell('A1').value, text);
    assert.equal((await read('#SPILL!', text)).getCell('B1').result, text);
  }
});

test('CSV imports keep additional Excel error labels as text and recognize enum errors', async () => {
  const book = new Workbook();
  const raw = [...extendedErrors, '#N/A'].join(',');
  const sheet = await book.csv.read(Readable.from([raw]));
  assert.deepEqual(sheet.getRow(1).values.slice(1), [...extendedErrors, { error: '#N/A' }]);
  for (const [i, error] of extendedErrors.entries()) sheet.getCell(1, i + 1).value = { error };
  assert.equal(strFromU8(await book.csv.writeBuffer()), raw);
});
