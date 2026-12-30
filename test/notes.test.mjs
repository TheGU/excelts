import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const rich = () => ({
  texts: [
    { text: ' Bold ', font: { bold: true, color: { argb: 'FF112233' } } },
    { text: 'normal & 李' },
  ],
  margins: { insetmode: 'custom', inset: [0.1, 0.2, 0.3, 0.4] },
  protection: { locked: 'False', lockText: 'False' },
  editAs: 'oneCells',
});
test('plain and rich notes preserve blank cells and positioning across multiple sheets', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const data = rich();
  s.getCell('B2').note = ' blank & _x0041_ ';
  s.getCell('C4').note = data;
  assert.equal(s.getCell('C4').note, data);
  data.texts[0].font.bold = false;
  s.getCell('C4').value = 12;
  assert.equal(s.dimensions.range, 'B2:C4');
  assert.equal(s.getCell('C4').note.texts[0].font.bold, false);
  s.getCell('C4').note.margins.inset[1] = 0.8;
  w.addWorksheet().getCell('A1').note = 'other';
  const copy = await new Workbook().xlsx.load(await w.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('B2').note, ' blank & _x0041_ ');
  assert.equal(copy.getWorksheet().getCell('B2').value, null);
  assert.equal(copy.getWorksheet().getCell('C4').value, 12);
  // Both writers omit an explicit false bold flag.
  const expected = structuredClone(data);
  delete expected.texts[0].font.bold;
  assert.deepEqual(copy.getWorksheet().getCell('C4').note, expected);
  assert.equal(copy.getWorksheet(2).getCell('A1').note, 'other');
});
test('notes follow sparse moves and removing the last one removes both parts and relationships', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.getCell('C3').note = 'Hello';
  s.insertRow(2, []);
  s.spliceColumns(1, 1);
  assert.equal(s.getCell('B4').note, 'Hello');
  s.getCell('B4').note = undefined;
  assert.equal(s.getCell('B4').note, undefined);
  const files = unzipSync(await w.xlsx.writeBuffer());
  assert.ok(!Object.keys(files).some((p) => p.endsWith('.vml') || p.includes('comments')));
  assert.doesNotMatch(strFromU8(files['xl/worksheets/sheet1.xml']), /legacyDrawing/);
});
test('comments can share a worksheet with a hyperlink and a table', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.addTable({ ref: 'B2', name: 'Notes', columns: [{ name: 'Field' }], rows: [['Hi']] });
  s.getCell('A1').value = { text: 'Home', hyperlink: 'https://example.org' };
  s.getCell('A1').note = 'URL';
  const copy = (await new Workbook().xlsx.load(await w.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('A1').note, 'URL');
  assert.equal(copy.getCell('A1').hyperlink, 'https://example.org');
  assert.equal(copy.getTable('Notes').name, 'Notes');
});
test('invalid note values and oversized imports roll back and a repeated reference is skipped', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet(),
    c = sheet.getCell('A1');
  c.note = 'Original';
  for (const bad of [
    { texts: null },
    { texts: {} },
    { texts: [{ text: {} }] },
    { texts: [{ text: 'x' }], editAs: 5 },
    { texts: [{ text: 'x' }], margins: { inset: [1, 2] } },
    { texts: [{ text: 'x' }], protection: { locked: 'bad' } },
  ])
    assert.throws(() => {
      c.note = bad;
    });
  assert.equal(c.note, 'Original');
  sheet.getCell('B2').note = 'Second';
  const bytes = await book.xlsx.writeBuffer();
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxNotes: 1 } }), { code: 'LIMIT' });
  const files = unzipSync(bytes),
    part = 'xl/comments1.xml';
  files[part] = strToU8(strFromU8(files[part]).replace('ref="B2"', 'ref="A1"'));
  assert.equal(book.getWorksheet(), sheet);
  const copy = (await new Workbook().xlsx.load(zipSync(files))).getWorksheet();
  assert.equal(copy.getCell('A1').note, 'Original');
  assert.equal(copy.getCell('B2').note, undefined);
});

test('rich note fields stay editable while replacing or clearing a note detaches prior handles', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('B1');
  cell.note = { texts: [{ text: 'Initial' }] };
  const view = cell.note;
  const runs = view.texts;
  const settings = rich();
  view.margins = settings.margins;
  assert.equal(view.margins, settings.margins);
  const margins = view.margins;
  view.protection = settings.protection;
  view.editAs = 'oneCells';
  assert.equal(view.texts, runs);
  view.texts = settings.texts;
  assert.equal(view.margins, margins);
  assert.equal(cell.note, view);
  assert.deepEqual(view, rich());
  const model = cell.model;
  model.comment.note.texts[0].text = 'Detached model';
  assert.deepEqual(view, rich());
  const saved = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  const restored = saved.getCell('B1');
  assert.deepEqual(restored.note, rich());
  restored.note.editAs = 'absolute';
  assert.equal(restored.model.comment.note.editAs, 'absolute');
  cell.note = 'Replacement';
  view.editAs = 'twoCells';
  assert.equal(cell.note, 'Replacement');
  cell.note = rich();
  const next = cell.note;
  cell.note = null;
  next.texts = [{ text: 'Detached' }];
  assert.equal(cell.note, undefined);
});

test('invalid live edits reject capture and can be repaired without replacing the note', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  cell.note = rich();
  const view = cell.note;
  const original = { ...view };
  for (const [key, value] of [
    ['texts', ''],
    ['texts', { length: 0 }],
    ['texts', [{ text: 'x'.repeat(32768) }]],
    ['margins', { inset: [0, 0, -1, 1] }],
    ['margins', 'custom'],
    ['protection', ['False']],
    ['protection', { locked: true }],
    ['editAs', 5],
  ]) {
    view[key] = value;
    assert.throws(() => cell.model, RangeError);
    await assert.rejects(book.xlsx.writeBuffer(), RangeError);
    view[key] = original[key];
    assert.deepEqual(cell.note, rich());
    for (const field of Object.keys(original)) assert.equal(view[field], original[field]);
  }
});

test('streaming commit captures note fields before the cell is released', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const row = writer.addWorksheet().addRow([1]);
  row.getCell(1).note = rich();
  const view = row.getCell(1).note;
  view.editAs = 'twoCells';
  row.commit();
  view.editAs = 'absolute';
  view.texts[0].text = 'Too late';
  view.texts[0].font.bold = false;
  view.margins.inset[1] = 0.9;
  view.protection.locked = 'True';
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.deepEqual(copy.getWorksheet().getCell('A1').note, { ...rich(), editAs: 'twoCells' });
});

test('shared rich notes retain live edits through splices and detach on model restore and import', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const note = rich();
  for (const addr of ['A1', 'B1']) {
    sheet.getCell(addr).value = addr;
    sheet.getCell(addr).note = note;
  }
  const originalModel = sheet.getCell('A1').model;
  sheet.spliceRows(1, 0, ['header']);
  sheet.spliceColumns(1, 0, ['id']);
  const first = sheet.getCell('B2');
  const second = sheet.getCell('C2');
  assert.equal(first.note, note);
  assert.equal(second.note, note);
  first.note.texts[0].font.color.argb = 'FF001199';
  first.note.texts.push({ text: '!' });
  assert.equal(second.note.texts[2].text, '!');
  assert.deepEqual(originalModel.comment.note, rich());
  const restored = sheet.getCell('A1');
  restored.model = originalModel;
  restored.note.texts[0].text = 'Independent';
  assert.deepEqual(originalModel.comment.note, rich());
  const loaded = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.deepEqual(loaded.getCell('B2').note, note);
  loaded.getCell('C2').note.texts[0].font.color.argb = 'FFFF3300';
  assert.deepEqual(loaded.getCell('B2').note, note);
  assert.equal(loaded.getCell('C2').model.comment.note.texts[0].font.color.argb, 'FFFF3300');
});

test('invalid nested edits cannot move a note or write a partial workbook', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const cell = sheet.getCell('B1');
  cell.value = 7;
  const note = rich();
  cell.note = note;
  note.margins.inset[2] = -1;
  assert.throws(() => sheet.spliceColumns(1, 0, [1]), RangeError);
  assert.equal(sheet.getCell('B1'), cell);
  assert.equal(cell.value, 7);
  assert.throws(() => book.model, RangeError);
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  note.margins.inset[2] = 0.3;
  note.protection.locked = true;
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  note.protection.locked = 'False';
  note.texts[0].text = 'x'.repeat(32767);
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  note.texts[0].text = 'Fixed';
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().getCell('B1').note, note);
});

test('note and drawing output capture margin and protection fields once per export', async () => {
  for (const streaming of [false, true]) {
    const book = streaming ? new stream.xlsx.WorkbookWriter() : new Workbook();
    const row = book.addWorksheet().addRow([1]);
    const note = rich();
    let reads = 0;
    Object.defineProperty(note.protection, 'locked', {
      enumerable: true,
      get() {
        reads++;
        return 'False';
      },
    });
    row.getCell(1).note = note;
    reads = 0;
    if (streaming) row.commit();
    const bytes = streaming
      ? (await book.commit(), book.stream.read())
      : await book.xlsx.writeBuffer();
    assert.equal(reads, 1);
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet().getCell('A1').note.protection.locked, 'False');
  }
});

test('streaming commit aborts on an invalid live note without publishing the row', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const row = writer.addWorksheet().addRow([1]);
  row.getCell(1).note = rich();
  row.getCell(1).note.margins.inset[0] = NaN;
  assert.throws(() => row.commit(), /Invalid note margins/);
  await assert.rejects(writer.commit(), /Invalid note margins/);
  assert.equal(writer.stream.read().length, 0);
});

test('empty note objects retain settings, allow later runs and differ from text and removal', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Notes');
  const original = rich();
  const cell = sheet.getCell('B2');
  cell.value = 'item';
  cell.note = original;
  original.texts.length = 0;
  sheet.getCell('A1').note = {};
  sheet.getCell('C3').note = '';
  sheet.getCell('D4').note = { texts: [{ text: '' }] };
  sheet.getCell('E5').note = { editAs: 'twoCells' };
  assert.equal(cell.note, original);
  const model = book.model;
  const record = model.worksheets[0].rows.find((row) => row.number === 2).cells[0];
  record.comment.author = 'Editor';
  const target = new Workbook();
  target.model = model;
  original.texts.push({ text: 'later' });
  const tab = target.getWorksheet();
  assert.deepEqual(tab.getCell('B2').note.texts, []);
  assert.equal(tab.getCell('B2').model.comment.author, 'Editor');
  const bytes = await target.xlsx.writeBuffer();
  const loaded = await new Workbook().xlsx.load(bytes);
  const copy = loaded.getWorksheet();
  assert.deepEqual(copy.getCell('A1').note.texts, []);
  assert.deepEqual(copy.getCell('B2').note, { ...rich(), texts: [] });
  assert.equal(copy.getCell('B2').model.comment.author, 'Editor');
  assert.equal(copy.getCell('C3').note, '');
  assert.equal(copy.getCell('D4').note, '');
  assert.equal(copy.getCell('E5').note.editAs, 'twoCells');
  copy.getCell('A1').note.texts.push({ text: 'Added' });
  copy.getCell('B2').note = null;
  const second = (await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer())).getWorksheet();
  assert.equal(second.getCell('A1').note, 'Added');
  assert.equal(second.getCell('B2').note, undefined);
  assert.equal(second.getCell('B2').value, 'item');
  assert.deepEqual(second.getCell('E5').note.texts, []);
});

test('empty comment text counts against limits and unknown content is ignored', async () => {
  const source = new Workbook(),
    sheet = source.addWorksheet('Notes');
  sheet.getCell('A1').note = 'first';
  sheet.getCell('B1').note = 'second';
  const parts = unzipSync(await source.xlsx.writeBuffer()),
    path = 'xl/comments1.xml';
  const xml = strFromU8(parts[path]);
  const replace = (text) =>
    zipSync({ ...parts, [path]: strToU8(xml.replaceAll(/<text>.*?<\/text>/g, text)) });
  const empty = replace('<text/>');
  const target = await new Workbook().xlsx.load(empty);
  const before = target.getWorksheet();
  assert.deepEqual(before.getCell('A1').note.texts, []);
  await assert.rejects(target.xlsx.load(empty, { limits: { maxNotes: 1 } }), { code: 'LIMIT' });
  assert.equal(target.getWorksheet(), before);
  for (const text of ['', '<text>unwrapped</text>', '<text><bad/></text>', '<text><r/></text>']) {
    const copy = (await new Workbook().xlsx.load(replace(text))).getWorksheet();
    const { note } = copy.getCell('B1');
    assert.equal((note.texts ?? []).map((run) => run.text).join(''), '', text);
  }
  assert.throws(() => {
    before.getCell('C1').value = { richText: { length: 0 } };
  }, RangeError);
});

test('streaming commits capture empty runs before later edits', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const row = writer.addWorksheet().addRow(['value']);
  const input = { texts: [], editAs: 'oneCells' };
  row.getCell(1).note = input;
  row.commit();
  input.texts.push({ text: 'late' });
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  const note = copy.getWorksheet().getCell('A1').note;
  assert.deepEqual(note.texts, []);
  assert.equal(note.editAs, 'oneCells');
});

async function noteShapes(bytes) {
  const files = unzipSync(bytes);
  return Object.keys(files)
    .filter((name) => name.endsWith('.vml'))
    .sort()
    .map((name) => {
      const xml = strFromU8(files[name]);
      return {
        blocks: xml.match(/<o:idmap v:ext="edit" data="([^"]*)"/)[1],
        ids: Array.from(xml.matchAll(/<v:shape id="_x0000_s(\d+)"/g), (m) => Number(m[1])),
      };
    });
}

test('note shape ids are distinct across sheets in both writers', async () => {
  const counts = [1024, 2, 0, 1];
  const fill = (book, commit) =>
    counts.forEach((count, i) => {
      const sheet = book.addWorksheet(`S${i}`);
      for (let n = 1; n <= count; n++) sheet.getCell(n, 1).note = `note ${i} ${n}`;
      sheet.getCell('C1').value = 1;
      if (commit) sheet.commit();
    });
  const document = new Workbook();
  fill(document);
  const writer = new stream.xlsx.WorkbookWriter();
  fill(writer, true);
  await writer.commit();
  for (const bytes of [await document.xlsx.writeBuffer(), writer.stream.read()]) {
    const [first, second, third] = await noteShapes(bytes);
    // 1,024 shapes pass the end of the first block, so the sheet claims two.
    assert.equal(first.blocks, '1,2');
    assert.deepEqual([first.ids[0], first.ids.at(-1)], [1025, 2048]);
    assert.deepEqual(second, { blocks: '3', ids: [3073, 3074] });
    assert.deepEqual(third, { blocks: '4', ids: [4097] });
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet('S0').getCell('A1024').note, 'note 0 1024');
    assert.equal(copy.getWorksheet('S1').getCell('A2').note, 'note 1 2');
    assert.deepEqual(await noteShapes(await copy.xlsx.writeBuffer()), [first, second, third]);
  }
});

test('1,023 notes stay in one block', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  for (let n = 1; n <= 1023; n++) sheet.getCell(n, 1).note = 'x';
  const [shapes] = await noteShapes(await book.xlsx.writeBuffer());
  assert.equal(shapes.blocks, '1');
  assert.equal(shapes.ids.at(-1), 2047);
});
