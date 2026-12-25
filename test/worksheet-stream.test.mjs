import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from 'excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const writer = () => new stream.xlsx.WorkbookWriter({ useSharedStrings: true });
const row = '<row r="2"><c r="B2" t="inlineStr"><is><t>李 &amp; Ada</t></is></c></row>';
test('sheet streams commit complete XML rows in sequence with ordinary rows', async () => {
  const book = writer();
  const sheet = book.addWorksheet('Mixed');
  assert.equal(Object.isFrozen(sheet), true);
  const plain = new Workbook().addWorksheet();
  assert.equal(Object.isFrozen(plain), true);
  assert.equal('stream' in plain, false);
  const input = sheet.stream;
  assert.equal(input, book.getWorksheet(1).stream);
  assert.equal(input.paused, true);
  input.resume();
  assert.equal(input.isPaused(), false);
  input.pause();
  assert.equal(input.isPaused(), true);
  const events = [];
  input.once('zipped', () => events.push('zipped'));
  const removed = () => events.push('removed');
  input.on('finish', removed).removeListener('finish', removed);
  input.on('finish', () => events.push('finish'));
  sheet.addRow(['Start']).commit();
  assert.equal(await input.write(Buffer.from(row)), true);
  assert.equal(sheet.findRow(2), undefined);
  sheet.addRow(['Third']).commit();
  await input.write(
    '<row r="4"><c r="A4"><v>9</v></c></row><row r="5"><c r="A5"><f>A4*2</f><v>18</v></c></row>',
  );
  assert.deepEqual(events, []);
  sheet.commit();
  sheet.commit();
  assert.deepEqual(events, ['zipped', 'finish']);
  await assert.rejects(input.write(row), /closed/);
  await book.commit();
  const bytes = book.stream.read();
  const parts = unzipSync(bytes);
  assert.match(strFromU8(parts['xl/sharedStrings.xml']), /李 &amp; Ada/);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet(1);
  assert.equal(copy.getCell('B2').value, '李 & Ada');
  assert.equal(copy.getCell('A3').value, 'Third');
  assert.equal(copy.getCell('A4').value, 9);
  assert.deepEqual(copy.getCell('A5').value, { formula: 'A4*2', result: 18 });
});
test('ending a sheet stream closes its rows and workbook commit finishes other sheets', async () => {
  const book = writer();
  const first = book.addWorksheet('First'),
    second = book.addWorksheet('Last');
  const events = [];
  first.stream.once('finish', () => events.push('First'));
  second.stream.once('finish', () => events.push('Last'));
  first.stream.end(row);
  assert.throws(() => first.addRow([1]));
  assert.deepEqual(events, ['First']);
  await book.commit();
  assert.deepEqual(events, ['First', 'Last']);
});
test('unsupported worksheet fragments abort the writer before publication', async () => {
  for (const chunk of [
    '<row r="1"/>',
    '<row r="2"></wrong>',
    '<sheetData/>',
    'unexpected text',
    '<row r="2"/>extra',
    '</sheetData>',
    '<row r="2"><c r="D2" t="s"><v>0</v></c></row>',
    '<row r="2"><c r="A4"/></row>',
    Buffer.from([255]),
    '<row r="2"><drawing/></row>',
    '<row r="2"><c r="A2"><v>1</v><extLst/></c></row>',
    '<row r="2"><c r="A2" t="inlineStr"><is><t>x</t><other/></is></c></row>',
    '<row r="2"><c r="A2"><f t="dataTable" ref="A2" r1="B1"/><v>1</v></c></row>',
    '<row r="2" ht="tall"/>',
    '<row r="2" hidden="maybe"/>',
    '<row r="2" outlineLevel="9"/>',
  ]) {
    const book = writer();
    const sheet = book.addWorksheet();
    sheet.addRow([1]).commit();
    await assert.rejects(sheet.stream.write(chunk));
    await assert.rejects(book.commit());
    assert.throws(() => sheet.addRow([2]));
  }
});
test('removed or aborted worksheet streams stay closed', async () => {
  const book = writer();
  const first = book.addWorksheet();
  book.removeWorksheet(first.id);
  await assert.rejects(first.stream.write(row), /closed/);
  const second = book.addWorksheet();
  book.abort();
  await assert.rejects(second.stream.write(row), /closed/);
});

test('late XML failures after disk spill cancel the entire export', async () => {
  const book = new stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet();
  const events = [];
  sheet.stream.on('finish', () => events.push('finish'));
  for (let i = 0; i < 100; i++) sheet.addRow(['x'.repeat(1024)]).commit();
  const bytes = new TextEncoder().encode('<row r="101"><c r="A101"><v>3</v></c></row><bad/>');
  await assert.rejects(sheet.stream.write(bytes.buffer), { code: 'UNSUPPORTED' });
  await assert.rejects(book.commit(), { code: 'UNSUPPORTED' });
  assert.deepEqual(events, []);
});

test('single-byte XML writes release rows as they close, including adjacent fragments', async () => {
  const book = writer();
  const sheet = book.addWorksheet();
  sheet.addRow(['Start']).commit();
  const bytes = Buffer.from(row.replace('Ada', 'Ada 🌱'));
  for (const byte of bytes.subarray(0, -1)) {
    assert.equal(await sheet.stream.write(Uint8Array.of(byte)), true);
    assert.equal(sheet.rowCount, 1);
  }
  await sheet.stream.write('>\n<ro');
  assert.equal(sheet.rowCount, 2);
  assert.equal(sheet.findRow(2), undefined);
  await sheet.stream.write('w r="3"><c r="A3"><v>7</v></c></row>   ');
  sheet.addRow([8]).commit();
  sheet.stream.end('<row r="5"><c r="A5"><v>9</v></c></row>');
  await book.commit();
  const copy = (await new Workbook().xlsx.load(book.stream.read())).getWorksheet();
  assert.equal(copy.getCell('B2').value, '李 & Ada 🌱');
  assert.deepEqual(
    ['A3', 'A4', 'A5'].map((a) => copy.getCell(a).value),
    [7, 8, 9],
  );
});

test('end, sheet commit and workbook commit reject incomplete XML before closure or output', async () => {
  for (const stop of ['end', 'sheet', 'workbook']) {
    for (const tail of [
      '<row r="2">',
      '<ro',
      '<row r="2"><c r="B2" t="inlineStr"><is><t>&am',
      Buffer.from([0xe6, 0x9d]),
    ]) {
      const book = writer();
      const sheet = book.addWorksheet();
      const events = [];
      sheet.stream.on('finish', () => events.push('finish'));
      sheet.stream.on('zipped', () => events.push('zipped'));
      sheet.addRow([1]).commit();
      await sheet.stream.write(tail);
      if (stop === 'end') assert.throws(() => sheet.stream.end(), { code: 'XML' });
      if (stop === 'sheet') assert.throws(() => sheet.commit(), { code: 'XML' });
      await assert.rejects(book.commit(), { code: 'XML' });
      assert.deepEqual(events, []);
      assert.equal(book.zip.pointer(), 0);
      assert.equal(sheet.committed, false);
      await assert.rejects(sheet.stream.write(row), /closed/);
    }
  }
});

test('unfinished bytes after a complete row cannot be hidden by a clean boundary', async () => {
  const book = writer();
  const sheet = book.addWorksheet();
  await sheet.stream.write(Buffer.concat([Buffer.from(row), Buffer.from([0xe6])]));
  assert.equal(sheet.rowCount, 2);
  await assert.rejects(book.commit(), { code: 'XML' });
  assert.equal(book.zip.pointer(), 0);
});

test('removal discards a partial row and abort discards pending XML after spool spill', async () => {
  const book = writer();
  const removed = book.addWorksheet();
  await removed.stream.write('<row r="1"><c');
  book.removeWorksheet(removed.id);
  await assert.rejects(removed.stream.write('/>'), /closed/);
  book.addWorksheet().addRow(['kept']).commit();
  await book.commit();
  const copy = await new Workbook().xlsx.load(book.stream.read());
  assert.equal(copy.getWorksheet().getCell('A1').value, 'kept');
  const aborted = writer();
  const sheet = aborted.addWorksheet();
  for (let i = 0; i < 100; i++) sheet.addRow([String(i).repeat(1024)]).commit();
  await sheet.stream.write('<row r="101"><c r="A101">');
  aborted.abort();
  await assert.rejects(sheet.stream.write('</c></row>'), /closed/);
  await assert.rejects(aborted.commit(), { name: 'AbortError' });
});

test('malformed continuations abort immediately and limits span writes', async () => {
  for (const [start, end, code] of [
    ['<row r="2"><c', '></row>', 'XML'],
    ['<row r="2"><bad', '/></row>', 'UNSUPPORTED'],
    ['<row r="2" extra="' + 'a'.repeat(40000), '" other="' + 'b'.repeat(30000) + '"/>', 'LIMIT'],
    [Buffer.from([0xe6]), Buffer.from([255]), 'XML'],
  ]) {
    const book = writer();
    const sheet = book.addWorksheet();
    await sheet.stream.write(start);
    await assert.rejects(sheet.stream.write(end), { code });
    await assert.rejects(book.commit(), { code });
  }
});

test('workbook commit checks pending fragments on every sheet before reporting completion', async () => {
  const book = writer();
  const a = book.addWorksheet('A');
  const b = book.addWorksheet('B');
  a.addRow(['ready']).commit();
  const events = [];
  a.stream.once('finish', () => events.push('A'));
  b.stream.once('finish', () => events.push('B'));
  await b.stream.write('<row');
  await assert.rejects(book.commit(), { code: 'XML' });
  assert.deepEqual(events, []);
  assert.equal(a.committed, false);
  assert.equal(book.zip.pointer(), 0);
});

test('an ordinary row cannot overtake XML still in progress', async () => {
  const book = writer();
  const sheet = book.addWorksheet();
  await sheet.stream.write('<row r="1"><c r="A1">');
  assert.throws(() => sheet.addRow([1]).commit(), { code: 'XML' });
  await assert.rejects(book.commit(), { code: 'XML' });
});

test('fragment boundaries distinguish quoted text, entities and incomplete tags', async () => {
  const book = writer();
  const sheet = book.addWorksheet();
  for (const piece of [
    '<row r="1" spans="1:1"><c r="A1" t="inlineStr"><is><t><![CDATA[</row>',
    ']]> &gt;',
    '</t></is></c></row>\n<row r="2"><c r="A2"><v>',
    '3',
    '</v></c></row>',
  ]) {
    await sheet.stream.write(piece);
  }
  await book.commit();
  const copy = (await new Workbook().xlsx.load(book.stream.read())).getWorksheet();
  assert.equal(copy.getCell('A1').value, '</row> >');
  assert.equal(copy.getCell('A2').value, 3);
});

test('trailing whitespace belongs to the XML budget and split inline text', async () => {
  const book = writer();
  const sheet = book.addWorksheet();
  await sheet.stream.write('<row r="1"><c r="A1" t="inlineStr"><is><t>keep  ');
  await sheet.stream.write(' the gap</t></is></c></row>\r\n');
  await book.commit();
  const bytes = book.stream.read();
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(copy.getCell('A1').value, 'keep   the gap');
  const limits = { maxText: 100_000 };
  await new Workbook().xlsx.load(bytes, { limits });
  const parts = unzipSync(bytes);
  const path = 'xl/worksheets/sheet1.xml';
  parts[path] = strToU8(strFromU8(parts[path]).replace('</row>', '</row>' + ' '.repeat(100_000)));
  await assert.rejects(new Workbook().xlsx.load(zipSync(parts), { limits }), {
    code: 'LIMIT',
    limit: 'maxText',
  });
  // Spaces fill an unfinished fragment. Each write alone is within the limit.
  const large = writer();
  const input = large.addWorksheet().stream;
  await input.write('<row r="1">');
  await assert.rejects(input.write(Buffer.alloc(64 * 1024 * 1024, 32)), {
    code: 'LIMIT',
    limit: 'maxInputBytes',
  });
  await assert.rejects(large.commit(), { code: 'LIMIT' });
});

test('corking and encoding labels leave per-write decoding and worksheet completion intact', async () => {
  const book = writer();
  const sheet = book.addWorksheet('Rows');
  const input = sheet.stream;
  assert.equal(input.corked, false);
  assert.equal(input.encoding, null);
  input.cork();
  input.cork();
  input.uncork();
  assert.equal(input.corked, false);
  input.setEncoding('hex');
  assert.equal(input.encoding, 'hex');
  assert.equal(input.isPaused(), true);
  input.cork();
  sheet.addRow(['Start']).commit();
  await input.write(row.slice(0, 9));
  await input.write(Buffer.from(row.slice(9)).toString('base64'), 'base64');
  await book.commit();
  assert.equal(input.corked, true);
  assert.equal(input.encoding, 'hex');
  const copy = await new Workbook().xlsx.load(book.stream.read());
  assert.equal(copy.getWorksheet().getCell('B2').value, '李 & Ada');
});

test('stream controls cannot reopen cancelled worksheets or retain incomplete rows', async () => {
  const book = writer(),
    sheet = book.addWorksheet('Rows');
  const input = sheet.stream;
  input.cork();
  input.setEncoding('base64');
  await input.write('<row r="2">');
  book.abort();
  input.uncork();
  input.setEncoding(null);
  assert.equal(input.encoding, null);
  assert.equal(input.corked, false);
  await assert.rejects(input.write('</row>'), /closed/);
  await assert.rejects(book.commit(), { name: 'AbortError' });
});

test('destroy notifies listeners without discarding split XML or buffered bytes', async (t) => {
  const book = writer();
  t.after(() => book.abort());
  const sheet = book.addWorksheet('Rows');
  const input = sheet.stream;
  const events = [];
  const reason = new Error('observed');
  input.on('error', (error) => events.push(error)).on('close', () => events.push('close'));
  input.on('zipped', () => events.push('zipped')).on('finish', () => events.push('finish'));
  input.cork();
  const split = row.indexOf('amp;');
  await input.write(row.slice(0, split));
  const before = input.toBuffer();
  input.destroyed = true;
  assert.equal(input.destroyed, false);
  assert.equal(input.destroy(), input);
  assert.equal(input.destroy(reason), input);
  await Promise.resolve();
  assert.deepEqual(events, []);
  await new Promise((resolve) => process.nextTick(resolve));
  assert.deepEqual(events, ['close', reason, 'close']);
  assert.deepEqual(input.toBuffer(), before);
  assert.equal(input.corked, true);
  await input.write(row.slice(split));
  sheet.addRow(['after']).commit();
  await book.commit();
  assert.deepEqual(events, ['close', reason, 'close', 'zipped', 'finish']);
  const saved = await new Workbook().xlsx.load(book.stream.read());
  assert.equal(saved.getWorksheet().getCell('B2').value, '李 & Ada');
  assert.equal(saved.getWorksheet().getCell('A3').value, 'after');
  assert.equal(input.destroy(), input);
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(input.destroyed, false);
  assert.deepEqual(events.slice(5), ['close']);
  await assert.rejects(input.write(row), /closed/);
});

test('destroy callbacks receive the original error synchronously and close survives a throwing callback', async (t) => {
  const book = writer();
  t.after(() => book.abort());
  const input = book.addWorksheet().stream;
  const events = [];
  input.on('error', () => events.push('error')).on('close', () => events.push('close'));
  const error = new Error('handled');
  const callbackError = new Error('callback');
  assert.equal(
    input.destroy(undefined, (value) => events.push(value)),
    input,
  );
  assert.throws(
    () =>
      input.destroy(error, (value) => {
        events.push(value);
        throw callbackError;
      }),
    callbackError,
  );
  assert.deepEqual(events, [null, error]);
  book.abort();
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(events, [null, error, 'close', 'close']);
  await assert.rejects(book.commit(), { name: 'AbortError' });
  await assert.rejects(input.write(row), /closed/);
});
