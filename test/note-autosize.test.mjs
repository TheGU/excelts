import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const vml = 'xl/drawings/vmlDrawing1.vml';
const drawing = (data) => strFromU8(unzipSync(data)[vml]);
const anchors = (data) =>
  [...drawing(data).matchAll(/<x:Anchor>([^<]*)/g)].map((m) => m[1].split(', ').map(Number));
const load = async (data) => (await new Workbook().xlsx.load(data)).getWorksheet();
async function save(note, address = 'B3', prepare) {
  const book = new Workbook(),
    sheet = book.addWorksheet('One');
  prepare?.(sheet);
  sheet.getCell(address).note = note;
  return book.xlsx.writeBuffer();
}
// Width and height in pixels, for default columns of 64 and rows of 20.
async function size(texts, extra) {
  const [left, dx, top, dy, right, ex, bottom, ey] = anchors(
    await save({ texts, autoSize: true, ...extra }),
  )[0];
  return [(right - left) * 64 + ex - dx, (bottom - top) * 20 + ey - dy];
}
const text = (value, font) => [{ text: value, ...(font && { font }) }];
const long = 'The quarterly figures include returns and exchanges. '.repeat(6);

test('autoSize marks the textbox and sizes the box to the text', async () => {
  const data = await save({ texts: text('Short'), autoSize: true });
  assert.match(drawing(data), /<v:textbox style="mso-fit-shape-to-text:t" inset=/);
  // The box starts where the default one does.
  assert.deepEqual(anchors(data)[0].slice(0, 4), [2, 6, 1, 14]);
  const [shortWidth, shortHeight] = await size(text('Short'));
  assert.ok(shortWidth > 30 && shortWidth < 80, String(shortWidth));
  assert.ok(shortHeight > 20 && shortHeight < 40, String(shortHeight));
  const [width, height] = await size(text(long));
  assert.ok(width > 250 && width <= 300, String(width));
  assert.ok(height > 100 && height < 200, String(height));
});

test('line breaks, fonts and wide characters change the size', async () => {
  const [width, height] = await size(text('one'));
  assert.ok((await size(text('one\ntwo\n\nfour')))[1] >= height + 3 * 15);
  assert.ok((await size(text('one\r\ntwo')))[1] === (await size(text('one\ntwo')))[1]);
  assert.ok((await size(text('one', { bold: true })))[0] > width);
  const large = await size(text('one', { size: 18 }));
  assert.ok(large[0] > width && large[1] > height);
  const latin = (await size(text('abcdefgh')))[0];
  assert.ok((await size(text('漢字漢字漢字漢字')))[0] > latin + 30);
  assert.ok((await size(text('漢'.repeat(60))))[1] >= 3 * 15);
  assert.ok((await size(text('x'.repeat(200))))[1] >= 4 * 15);
  const wide = { margins: { insetmode: 'custom', inset: [1, 1, 1, 1] } };
  assert.ok((await size(text('one'), wide))[1] > height + 40);
});

test('the box follows column widths and row heights', async () => {
  const note = { texts: text(long), autoSize: true };
  const plain = anchors(await save(note))[0];
  const wide = anchors(await save(note, 'B3', (s) => (s.getColumn(3).width = 60)))[0];
  assert.ok(wide[4] < plain[4]);
  const tall = anchors(await save(note, 'B3', (s) => (s.getRow(2).height = 150)))[0];
  assert.ok(tall[6] < plain[6]);
});

test('the box stays inside the grid at the last row and column', async () => {
  const [left, , top, , right, ex, bottom, ey] = anchors(
    await save({ texts: text(long), autoSize: true }, 'XFD1048576'),
  )[0];
  assert.equal(right, 16383);
  assert.equal(bottom, 1048575);
  assert.ok(ex <= 64 && ey <= 20);
  assert.ok((right - left) * 64 > 250 && (bottom - top) * 20 > 100);
});

test('an explicit anchor wins, and other notes are written as before', async () => {
  const anchor = '1, 2, 3, 4, 5, 6, 7, 8';
  const data = await save({ texts: text(long), autoSize: true, anchor });
  assert.deepEqual(anchors(data)[0], [1, 2, 3, 4, 5, 6, 7, 8]);
  assert.equal((await load(data)).getCell('B3').note.anchor, anchor);
  const off = drawing(await save({ texts: text(long), autoSize: false }));
  assert.equal(off, drawing(await save({ texts: text(long) })));
  assert.doesNotMatch(off, /mso-fit/);
});

test('autoSize loads again and follows later edits of the text', async () => {
  const data = await save({ texts: text('Short'), autoSize: true });
  const book = await new Workbook().xlsx.load(data);
  const note = book.getWorksheet().getCell('B3').note;
  assert.equal(note.autoSize, true);
  assert.equal(note.anchor, undefined);
  note.texts = text(long);
  assert.deepEqual(
    anchors(await book.xlsx.writeBuffer()),
    anchors(await save({ texts: text(long), autoSize: true })),
  );
});

test('the textbox flag is read in its other spellings', async () => {
  const parts = unzipSync(await save({ texts: text('a'), autoSize: true }));
  for (const [style, expected] of [
    ['mso-direction-alt:auto; mso-fit-shape-to-text: true', true],
    ['MSO-FIT-SHAPE-TO-TEXT:1;', true],
    ['mso-fit-shape-to-text:f', undefined],
    ['text-align:left', undefined],
  ]) {
    const data = zipSync({
      ...parts,
      [vml]: strToU8(strFromU8(parts[vml]).replace('mso-fit-shape-to-text:t', style)),
    });
    const note = (await load(data)).getCell('B3').note;
    assert.equal(note.autoSize, expected, style);
  }
});

test('models keep autoSize and other types are rejected', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('One');
  sheet.getCell('A1').note = { texts: text('a'), autoSize: true };
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal(copy.getWorksheet().getCell('A1').note.autoSize, true);
  const other = new Workbook().addWorksheet('Two');
  other.model = sheet.model;
  assert.equal(other.getCell('A1').note.autoSize, true);
  assert.throws(() => (sheet.getCell('A1').note = { texts: [], autoSize: 'yes' }), TypeError);
  assert.equal(sheet.getCell('A1').note.autoSize, true);
  sheet.getCell('A2').note = { texts: text('a'), autoSize: null };
  assert.equal(sheet.model.rows[1].cells[0].comment.note.autoSize, undefined);
});

test('the streaming writer sizes boxes by committed rows', async () => {
  const note = { texts: text(long), autoSize: true };
  const out = new PassThrough(),
    chunks = [];
  out.on('data', (chunk) => chunks.push(chunk));
  const book = new stream.xlsx.WorkbookWriter({ stream: out });
  const sheet = book.addWorksheet('One');
  sheet.getRow(2).height = 150;
  sheet.getCell('B3').note = note;
  sheet.getRow(3).commit();
  await book.commit();
  assert.deepEqual(
    anchors(Buffer.concat(chunks)),
    anchors(await save(note, 'B3', (s) => (s.getRow(2).height = 150))),
  );
});
