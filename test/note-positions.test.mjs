import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const position = '1, 34, 2, 9, 4, 51, 8, 4';
const drawing = 'xl/drawings/vmlDrawing1.vml';
const note = () => ({ texts: [{ text: 'Review' }], anchor: position });

function anchors(bytes) {
  return [...strFromU8(unzipSync(bytes)[drawing]).matchAll(/<x:Anchor>(.*?)<\/x:Anchor>/g)].map(
    (match) => match[1],
  );
}
function replace(bytes, markup) {
  const parts = unzipSync(bytes);
  parts[drawing] = strToU8(
    strFromU8(parts[drawing]).replace(/<x:Anchor>.*?<\/x:Anchor>/, () => markup),
  );
  return zipSync(parts);
}

test('custom note placement survives XLSX and detached workbook and cell models', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Notes');
  const source = sheet.getCell('D5');
  source.note = note();
  const model = source.model;
  assert.equal(model.comment.note.anchor, position);
  model.comment.author = 'Pat';
  model.comment.note.anchor = '1,34,2,9, 4, 51, 8, 4';
  source.model = model;
  model.comment.note.anchor = 'invalid';
  const restored = new Workbook();
  restored.model = structuredClone(book.model);
  const bytes = await restored.xlsx.writeBuffer();
  assert.deepEqual(anchors(bytes), [position]);
  const copy = await new Workbook().xlsx.load(bytes);
  const cell = copy.getWorksheet().getCell('D5');
  assert.equal(cell.note.anchor, position);
  assert.equal(cell.model.comment.author, 'Pat');
  cell.note.texts[0].text = 'Edited';
  cell.note.anchor = '0, 1, 1, 2, 0, 3, 1, 4';
  const edited = await copy.xlsx.writeBuffer();
  assert.deepEqual(anchors(edited), [cell.note.anchor]);
  const again = (await new Workbook().xlsx.load(edited)).getWorksheet().getCell('D5');
  assert.equal(again.note.texts[0].text, 'Edited');
  assert.equal(again.model.comment.author, 'Pat');
  delete again.note.anchor;
  assert.deepEqual(anchors(await again.workbook.xlsx.writeBuffer()), ['4, 6, 3, 14, 6, 2, 7, 16']);
});

test('generated positions track moves and custom rectangles keep their coordinates', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A1').note = 'Plain';
  sheet.getCell('B2').note = { texts: [{ text: 'Bold', font: { bold: true } }] };
  sheet.getCell('C3').note = note();
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  copy.getWorksheet().insertRow(1, []);
  copy.getWorksheet().spliceColumns(1, 0, []);
  assert.equal(copy.getWorksheet().getCell('B2').note, 'Plain');
  assert.deepEqual(anchors(await copy.xlsx.writeBuffer()), [
    '2, 6, 0, 14, 4, 2, 4, 16',
    '3, 6, 1, 14, 5, 2, 5, 16',
    position,
  ]);
});

test('ExcelJS default rectangle beyond the bottom right corner is recognized before bounds checks', async () => {
  const book = new Workbook();
  book.addWorksheet().getCell('XFD1048576').note = 'Edge';
  const bytes = await book.xlsx.writeBuffer();
  const incoming = replace(
    bytes,
    '<x:Anchor>16384, 6, 1048574, 14, 16386, 2, 1048578, 16</x:Anchor>',
  );
  const copy = await new Workbook().xlsx.load(incoming);
  assert.equal(copy.getWorksheet().getCell('XFD1048576').note, 'Edge');
  assert.deepEqual(anchors(await copy.xlsx.writeBuffer()), [
    '16381, 6, 1048571, 14, 16383, 2, 1048575, 16',
  ]);
  const variant = replace(
    bytes,
    '<x:Anchor>16384, 7, 1048574, 14, 16386, 2, 1048578, 16</x:Anchor>',
  );
  const outside = await new Workbook().xlsx.load(variant);
  assert.equal(outside.getWorksheet().getCell('XFD1048576').note, 'Edge');
});

test('explicit anchors accept the last cell and bounded offsets without allocating the grid', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  const anchor = '0, 0, 0, 0, 16383, 65535, 1048575, 65535';
  cell.note = { ...note(), anchor };
  const bytes = await book.xlsx.writeBuffer();
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(copy.getCell('A1').note.anchor, anchor);
  assert.equal(copy.rowCount, 1);
  assert.equal(copy.columnCount, 0);
  const unpositioned = (await new Workbook().xlsx.load(replace(bytes, ''))).getWorksheet();
  assert.equal(unpositioned.getCell('A1').note, 'Review');
});

test('invalid coordinates are ignored on import and rejected on assignment', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('D5');
  cell.note = 'Original';
  const original = await book.xlsx.writeBuffer();
  const bad = [
    '',
    '1, 2',
    '0,0,0,0,1,0,1,0,2',
    '-1,0,0,0,1,0,1,0',
    '1.5,0,0,0,2,0,1,1',
    '0,0,0,0,NaN,0,1,0',
    '0,0,0,0,16384,0,1,0',
    '0,0,0,0,1,0,1048576,0',
    '0,0,0,0,1,65536,2,0',
    '0,0,0,0,1,0,2,65536',
    '4,1,2,3,1,5,8,9',
    '0,0,1,4,3,0,1,4',
  ];
  for (const anchor of [
    ...bad,
    '0,0,0,0,1,1,1,1<evil/>',
    null,
    123,
    {},
    [1, 2, 3, 4, 5, 6, 7, 8],
  ]) {
    assert.throws(() => {
      cell.note = { ...note(), anchor };
    }, RangeError);
    assert.equal(cell.note, 'Original');
  }
  for (const anchor of bad) {
    const markup = `<x:Anchor>${anchor}</x:Anchor>`;
    const copy = await new Workbook().xlsx.load(replace(original, markup));
    assert.equal(copy.getWorksheet().getCell('D5').note, 'Original', anchor);
  }
  const nested = replace(original, `<x:Anchor>${position}<evil/></x:Anchor>`);
  const twice = replace(original, `<x:Anchor>${position}</x:Anchor>`.repeat(2));
  for (const bytes of [nested, twice]) {
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet().getCell('D5').note.anchor, position);
  }
});

test('anchor values are captured once and streaming notes detach at row commit', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const row = writer.addWorksheet().addRow([7]);
  let reads = 0;
  const live = {
    texts: note().texts,
    get anchor() {
      reads++;
      return reads === 1 ? position : 'invalid';
    },
  };
  row.getCell(1).note = live;
  reads = 0;
  row.commit();
  assert.equal(reads, 1);
  await writer.commit();
  const bytes = writer.stream.read();
  assert.deepEqual(anchors(bytes), [position]);
  assert.equal(
    (await new Workbook().xlsx.load(bytes)).getWorksheet().getCell('A1').note.anchor,
    position,
  );
});

test('a bad live anchor is rejected before document or streaming output', async () => {
  for (const streaming of [false, true]) {
    const book = streaming ? new stream.xlsx.WorkbookWriter() : new Workbook();
    const row = book.addWorksheet().addRow([1]);
    row.getCell(1).note = note();
    row.getCell(1).note.anchor = 'bad';
    if (streaming) {
      assert.throws(() => row.commit(), RangeError);
      await assert.rejects(book.commit(), RangeError);
      assert.equal(book.stream.read().length, 0);
    } else {
      assert.throws(() => book.model, RangeError);
      await assert.rejects(book.xlsx.writeBuffer(), RangeError);
    }
  }
});
