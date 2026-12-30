import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough, Readable } from 'node:stream';
import { Workbook, stream, XlsxReadError } from '@thegu/excelts';
import { strToU8, unzipSync, zipSync } from 'fflate';

async function sample() {
  const book = new Workbook();
  book.properties.date1904 = true;
  const s = book.addWorksheet('First');
  s.getColumn(2).width = 18;
  s.getCell('B2').value = 'Hello 梅';
  s.getCell('C2').value = new Date('2025-12-05T00:00:00Z');
  s.getCell('B2').font = { bold: true };
  s.getCell('C5').value = { formula: '1+2', result: 3 };
  s.getCell('D5').value = { text: 'site', hyperlink: 'https://example.org/' };
  book.addWorksheet('Last', { state: 'hidden' }).addRow([true, false]);
  return book.xlsx.writeBuffer();
}
const open = (data, options) => new stream.xlsx.WorkbookReader(Readable.from([data]), options);
test('stream reader yields sparse rows, cached styles, column widths, links and sheet metadata', async () => {
  const reader = open(await sample(), { styles: 'cache', hyperlinks: 'cache' });
  const tabs = [];
  for await (const sheet of reader) {
    tabs.push([sheet.name, sheet.state]);
    const seen = [];
    for await (const row of sheet) {
      seen.push(row.number);
      assert.equal(row.worksheet, sheet);
      if (row.number === 2) {
        assert.equal(row.getCell('B').value, 'Hello 梅');
        assert.equal(row.getCell('B').font.bold, true);
        assert.equal(row.getCell('C').value.toISOString(), '2025-12-05T00:00:00.000Z');
      } else if (row.number === 5)
        assert.deepEqual(row.getCell('C').value, { formula: '1+2', result: 3 });
      else assert.equal(row.getCell(2).value, false);
    }
    if (sheet.id === 1) {
      assert.deepEqual(seen, [2, 5]);
      assert.equal(sheet.getColumn(2).width, 18);
      assert.equal(sheet.dimensions.range, 'B2:D5');
      assert.equal(sheet.hyperlinks.D5.ref, 'D5');
      assert.equal(sheet.findRow(5), undefined);
    }
  }
  assert.deepEqual(tabs, [
    ['First', 'visible'],
    ['Last', 'hidden'],
  ]);
});
test('stream reader honors byte, XML, row and cancellation budgets', async () => {
  const data = await sample();
  for (const key of [
    'maxInputBytes',
    'maxEntryBytes',
    'maxExpandedBytes',
    'maxCells',
    'maxRows',
    'maxDepth',
    'maxSharedStrings',
  ]) {
    const reader = open(data, { limits: { [key]: 1 } });
    await assert.rejects(reader.read(), (e) => e instanceof XlsxReadError && e.limit === key);
  }
  const controller = new AbortController();
  const reader = open(data, { signal: controller.signal });
  reader.on('worksheet', (sheet) => sheet.once('row', () => controller.abort()));
  await assert.rejects(reader.read(), { code: 'ABORTED' });
  const files = unzipSync(data);
  files['xl/worksheets/sheet1.xml'] = strToU8('<!DOCTYPE root><root/>');
  await assert.rejects(open(zipSync(files)).read(), { code: 'XML' });
});

import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
test('file iteration can stop early, skip sheets, and resume with a fresh read', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'reader-test-'));
  try {
    const filename = join(folder, 'data.xlsx');
    const writer = new stream.xlsx.WorkbookWriter({ filename });
    const sheet = writer.addWorksheet('Many');
    for (let i = 1; i <= 7000; i++) sheet.addRow([i, '行' + i]).commit();
    writer.addWorksheet('Second').addRow(['done']).commit();
    await writer.commit();
    const reader = new stream.xlsx.WorkbookReader(filename);
    let first;
    for await (const s of reader) {
      first = s;
      for await (const row of s) {
        assert.equal(row.getCell(1).value, 1);
        break;
      }
      break;
    }
    await assert.rejects(first.read(), /no longer/);
    const source = reader.stream;
    assert.equal(source.path, filename);
    assert.equal(source.readableEnded, true);
    const seen = [];
    for await (const s of reader) {
      if (s.id === 1) continue;
      for await (const row of s) seen.push(row.getCell(1).value);
    }
    assert.deepEqual(seen, ['done']);
    assert.notEqual(reader.stream, source);
    assert.equal(reader.stream.path, filename);
    let count = 0;
    for await (const s of reader) {
      if (s.id !== 1) continue;
      for await (const row of s) {
        count++;
        assert.equal(row.getCell(2).value, '行' + count);
        if (count % 1500 === 0) await new Promise((resolve) => setTimeout(resolve, 2));
      }
    }
    assert.equal(count, 7000);
  } finally {
    await rm(folder, { recursive: true, force: true });
  }
});

test('read and parse expose worksheet, hyperlink, index, entry and terminal events', async () => {
  const data = await sample();
  const reader = open(data, { entries: 'emit', hyperlinks: 'emit', sharedStrings: 'emit' });
  const entries = [],
    events = [],
    links = [],
    targets = [];
  reader.on('entry', (info) => entries.push(info.type));
  reader.on('hyperlinks', (linksReader) => {
    linksReader.on('hyperlink', (link) => targets.push(link.target));
    void linksReader.read();
  });
  reader.on('worksheet', (sheet) => {
    events.push(sheet.name);
    sheet.on('row', (row) => {
      events.push(row.number);
      if (row.number === 2) {
        assert.deepEqual(row.getCell('B').value, { sharedString: 0 });
        assert.equal(typeof row.getCell('C').value, 'number');
      }
    });
    sheet.on('hyperlink', (link) => links.push(link.ref));
    sheet.on('finished', () => events.push('sheet finished'));
  });
  reader.once('end', () => events.push('end')).on('finished', () => events.push('finished'));
  await reader.read();
  assert.deepEqual(events, [
    'First',
    2,
    5,
    'sheet finished',
    'Last',
    1,
    'sheet finished',
    'end',
    'finished',
  ]);
  assert.deepEqual(links, ['D5']);
  assert.deepEqual(targets, ['https://example.org/']);
  assert.ok(entries.includes('workbook') && entries.includes('shared-strings'));
  const strings = [];
  for await (const event of open(data, { sharedStrings: 'emit', worksheets: 'ignore' }).parse())
    strings.push(event);
  assert.deepEqual(strings, [
    { index: 0, text: 'Hello 梅' },
    { index: 1, text: 'site' },
  ]);
  const ignored = open(data, { sharedStrings: 'ignore', worksheets: 'ignore' });
  ignored.on('worksheet', () => assert.fail('worksheet was not skipped'));
  await ignored.read();
  assert.equal(ignored.sharedStrings, undefined);
});

test('standalone worksheet reader handles tiny byte chunks and inline UTF-8', async () => {
  const book = new Workbook();
  book.addWorksheet().addRow(['Hello 梅', 123]);
  const bytes = unzipSync(await book.xlsx.writeBuffer({ useSharedStrings: false }))[
    'xl/worksheets/sheet1.xml'
  ];
  const reader = new stream.xlsx.WorksheetReader({
    workbook: book,
    id: 4,
    entry: Readable.from(Array.from(bytes, (x) => Uint8Array.of(x))),
    options: {},
  });
  const result = [];
  for await (const batch of reader.parse())
    for (const event of batch) result.push(event.value.getCell(1).value);
  assert.deepEqual(result, ['Hello 梅']);
});
test('reader rejects malformed archives, damaged worksheet CRC and errors without swallowing failures', async () => {
  const data = await sample();
  const files = unzipSync(data);
  const corrupt = zipSync(files, { level: 0 });
  const pos = Buffer.from(corrupt).indexOf(Buffer.from('1+2'));
  assert.ok(pos > 0);
  corrupt[pos] = 51;
  await assert.rejects(open(corrupt).read(), { code: 'ARCHIVE' });
  let error;
  const reader = open(new Uint8Array([1, 2, 3]));
  reader.on('error', (e) => {
    error = e;
  });
  reader.on('finished', () => assert.fail('failed reader completed'));
  await reader.read();
  assert.equal(error.code, 'ARCHIVE');
});

test('shared formula followers remain readable after releasing their master row', async () => {
  const book = new Workbook();
  const s = book.addWorksheet();
  s.fillFormula('B2:B4', 'A2*2', [2, 4, 6]);
  const rows = [];
  for await (const tab of open(await book.xlsx.writeBuffer()))
    for await (const row of tab) rows.push(row);
  assert.equal(rows[2].getCell('B').formula, 'A4*2');
  assert.deepEqual(rows[2].getCell('B').value, { sharedFormula: 'B2', result: 6 });
  assert.equal(rows[2].worksheet.findRow(2), undefined);
});

test('shared-string parse events support both the README switch and the raw ExcelJS record', async () => {
  const expected = [
    { index: 0, text: 'Hello 梅' },
    { index: 1, text: 'site' },
  ];
  const raw = [],
    values = [];
  for await (const item of open(await sample(), {
    sharedStrings: 'emit',
    worksheets: 'ignore',
  }).parse()) {
    const { eventType, value } = item;
    assert.equal(eventType, 'shared-strings');
    assert.deepEqual(Object.keys(item), ['index', 'text']);
    raw.push({ ...item });
    values.push(value);
  }
  assert.deepEqual(raw, expected);
  assert.deepEqual(values, expected);
});

test('read emits each unique shared string exactly once before indexed rows only in emit mode', async () => {
  const workbook = new Workbook();
  const richText = { richText: [{ text: 'Name', font: { bold: true } }, { text: ' 李' }] };
  workbook.addWorksheet().addRow([richText, 'one', 'one', richText]);
  const bytes = await workbook.xlsx.writeBuffer();
  for (const sharedStrings of ['emit', 'ignore', 'cache']) {
    const reader = open(bytes, { sharedStrings });
    const events = [];
    const reading = reader.read();
    reader.on('shared-strings', (entry) => events.push(entry));
    reader.on('worksheet', (sheet) => sheet.on('row', (row) => events.push(row.number)));
    reader.on('end', () => events.push('end'));
    await reading;
    const expected =
      sharedStrings === 'emit'
        ? [
            { index: 0, text: richText },
            { index: 1, text: 'one' },
          ]
        : [];
    assert.deepEqual(events, [...expected, 1, 'end']);
    if (sharedStrings !== 'cache') assert.equal(reader.sharedStrings, undefined);
  }
});

test('a shared-string listener failure stops the read, cleans up and reports one error', async () => {
  const bytes = await sample();
  const reader = open(bytes, { sharedStrings: 'emit' });
  const events = [],
    failure = new Error('listener failed');
  reader.once('shared-strings', () => {
    throw failure;
  });
  reader.on('error', (error) => events.push(error));
  reader.on('worksheet', () => events.push('sheet'));
  reader.on('finished', () => events.push('finished'));
  await reader.read();
  assert.deepEqual(events, [failure]);
  await reader.read(Readable.from([bytes]));
  assert.deepEqual(events, [failure, 'sheet', 'sheet', 'finished']);
});

test('reader exposes its current input and validated workbook relationships through early exit and reuse', async () => {
  const bytes = await sample();
  const source = Readable.from([bytes]);
  const reader = new stream.xlsx.WorkbookReader(source);
  const iterator = reader.parse();
  assert.equal(reader.stream, undefined);
  assert.equal(reader.workbookRels, undefined);
  const first = await iterator.next();
  assert.equal(first.value.eventType, 'worksheet');
  assert.equal(reader.stream, source);
  const rels = reader.workbookRels;
  const tabs = rels.filter((item) => item.Type.endsWith('/worksheet'));
  assert.deepEqual(
    tabs.map((item) => item.Target),
    ['worksheets/sheet1.xml', 'worksheets/sheet2.xml'],
  );
  assert.ok(tabs.every((item) => item.Id));
  assert.throws(() => {
    tabs[0].Target = 'wrong.xml';
  }, TypeError);
  assert.throws(() => rels.pop(), TypeError);
  const sheet = first.value.value;
  const chunks = sheet.iterator;
  assert.equal(typeof chunks[Symbol.asyncIterator], 'function');
  await iterator.return();
  assert.equal(reader.workbookRels, rels);
  assert.equal(reader.stream, source);
  // The sheet outlives the loop. Its rows and its iterator share one source of bytes.
  assert.match(Buffer.from((await chunks.next()).value).toString(), /^<\?xml/);
  await chunks.return();
  await assert.rejects(sheet.read(), { code: 'XML' });
  await assert.rejects(sheet.read(), /no longer available/);
  const broken = Readable.from([Buffer.from('broken')]);
  await assert.rejects(reader.read(broken), XlsxReadError);
  assert.equal(reader.stream, broken);
  assert.equal(reader.workbookRels, undefined);
  const next = Readable.from([bytes]);
  await reader.read(next);
  assert.equal(reader.stream, next);
  assert.deepEqual(reader.workbookRels, rels);
  assert.notEqual(reader.workbookRels, rels);
});

test('reader retains original absolute relationship targets after package validation', async () => {
  const files = unzipSync(await sample());
  const path = 'xl/_rels/workbook.xml.rels';
  const xml = new TextDecoder().decode(files[path]);
  const target = 'Target="worksheets/sheet1.xml"';
  files[path] = strToU8(
    xml.replace(target, 'Target="/xl/worksheets/sheet1.xml" TargetMode="Internal"'),
  );
  const reader = open(zipSync(files));
  await reader.read();
  const item = reader.workbookRels.find((rel) => rel.Target.startsWith('/'));
  assert.equal(item.Target, '/xl/worksheets/sheet1.xml');
  assert.equal(item.TargetMode, 'Internal');
  files[path] = strToU8(xml.replace(target, 'Target="worksheets/missing.xml"'));
  await assert.rejects(reader.read(Readable.from([zipSync(files)])), XlsxReadError);
  assert.equal(reader.workbookRels, undefined);
});

test('runtime worksheet iterator and declared entry use the same parser and input budget', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet().addRow([7]);
  const xml = unzipSync(await workbook.xlsx.writeBuffer())['xl/worksheets/sheet1.xml'];
  for (const key of ['iterator', 'entry']) {
    const source = Readable.from([xml]);
    const sheet = new stream.xlsx.WorksheetReader({
      workbook,
      id: 9,
      [key]: source,
      options: { worksheets: 'emit' },
    });
    assert.equal(sheet.iterator, source);
    const seen = [];
    for await (const row of sheet) seen.push(row.getCell(1).value);
    assert.deepEqual(seen, [7]);
    await assert.rejects(sheet.read(), /no longer available/);
  }
  const limited = new stream.xlsx.WorksheetReader({
    workbook,
    id: 3,
    iterator: Readable.from([xml]),
    options: { worksheets: 'emit', limits: { maxInputBytes: 1 } },
  });
  await assert.rejects(
    limited.read(),
    (error) => error instanceof XlsxReadError && error.limit === 'maxInputBytes',
  );
  assert.throws(() => new stream.xlsx.WorksheetReader({ workbook, id: 3, options: {} }), TypeError);
});

test('aborting a second read closes its active stream and releases the previous relationship list', async () => {
  const reader = open(await sample());
  await reader.read();
  assert.ok(reader.workbookRels.length);
  const input = new PassThrough();
  const controller = new AbortController();
  const listening = new Promise((resolve) => input.once('newListener', resolve));
  const pending = reader.read(input, { signal: controller.signal });
  input.write(Uint8Array.of(1));
  await listening;
  assert.equal(reader.stream, input);
  assert.equal(reader.workbookRels, undefined);
  controller.abort();
  await assert.rejects(pending, { code: 'ABORTED' });
  assert.equal(input.destroyed, true);
  assert.equal(reader.stream, input);
  assert.equal(reader.workbookRels, undefined);
});

test('cached rich strings share cell edits across rows without changing the reader registry', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const label = { richText: [{ text: 'Start', font: { bold: true } }, { text: ' here' }] };
  sheet.addRows([[label], [label]]);
  const reader = open(await book.xlsx.writeBuffer(), { sharedStrings: 'cache' });
  let first;
  for await (const tab of reader) {
    for await (const row of tab) {
      const cell = row.getCell(1);
      if (row.number === 1) {
        first = cell.value;
        first.richText[0].text = 'Changed';
      } else {
        assert.equal(cell.value, first);
        assert.equal(cell.text, 'Changed here');
      }
    }
  }
  assert.equal(reader.sharedStrings[0].richText[0].text, 'Start');
});

test('stream reader resolves reversed formula references before releasing the master', async () => {
  const book = new Workbook();
  book.addWorksheet('Data').fillFormula('B2:B4', 'A2*2', [2, 4, 6]);
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(
    new TextDecoder().decode(files[path]).replace(/(<f [^>]*ref=")B2:B4"/, '$1B4:B2"'),
  );
  const rows = [];
  for await (const tab of open(zipSync(files))) for await (const row of tab) rows.push(row);
  assert.equal(rows[0].getCell(2).value.ref, 'B2:B4');
  assert.equal(rows[2].getCell(2).formula, 'A4*2');
  assert.equal(rows[2].getCell(2).result, 6);
});

test('null keeps the input and the options of the reader', async () => {
  const bytes = await sample();
  const seen = async (reader, ...args) => {
    const values = [];
    reader.on('worksheet', (sheet) =>
      sheet.on('row', (row) => values.push(row.getCell('B').value)),
    );
    await reader.read(...args);
    return values;
  };
  const indexed = { sharedStrings: 'ignore' };
  const strings = ['Hello 梅', null, false];
  const indexes = [{ sharedString: 0 }, null, false];
  assert.deepEqual(await seen(open(bytes), null, indexed), indexes);
  assert.deepEqual(await seen(open(bytes), null, null), strings);
  assert.deepEqual(await seen(open(bytes, indexed), null, null), indexes);
  assert.deepEqual(await seen(open(bytes, indexed), Readable.from([bytes]), null), indexes);
  const sheets = [];
  for await (const { eventType } of open(bytes).parse(null, null)) sheets.push(eventType);
  assert.deepEqual(sheets, ['worksheet', 'worksheet']);
  const files = unzipSync(bytes);
  const direct = new stream.xlsx.WorksheetReader({
    workbook: new Workbook(),
    id: 1,
    entry: Readable.from([files['xl/worksheets/sheet2.xml']]),
    options: null,
  });
  const rows = [];
  for await (const row of direct) rows.push(row.values);
  assert.deepEqual(rows, [[, true, false]]);
});

test('an input that is neither a path nor a stream is named in the error', async () => {
  const { WorkbookReader } = stream.xlsx;
  const bytes = Buffer.from(await sample());
  for (const [input, name] of [
    [5, '5'],
    [null, 'null'],
    [undefined, 'undefined'],
    [{}, '[object Object]'],
    // ExcelJS puts the text of all bytes here.
    [bytes, '[object Uint8Array]'],
    [bytes.buffer, '[object ArrayBuffer]'],
  ]) {
    const expected = { message: 'Could not recognise input: ' + name };
    await assert.rejects(new WorkbookReader(input).read(), expected);
    await assert.rejects(async () => {
      for await (const _ of new WorkbookReader(input));
    }, expected);
    const reader = new WorkbookReader(input);
    const errors = [];
    reader.on('error', (error) => errors.push(error.message));
    await reader.read();
    assert.deepEqual(errors, [expected.message]);
    await reader.read(Readable.from([bytes]));
    assert.equal(errors.length, 1);
  }
});
