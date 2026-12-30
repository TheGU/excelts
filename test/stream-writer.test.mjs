import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough, Writable } from 'node:stream';
import ExcelTS, { Workbook } from '@thegu/excelts';
import { unzipSync, strFromU8 } from 'fflate';

const Writer = (options) => new ExcelTS.stream.xlsx.WorkbookWriter(options);

test('stream writer releases committed sparse rows and writes interleaved sheets', async () => {
  const writer = Writer({ useStyles: true, useSharedStrings: true, zip: { store: true } });
  const a = writer.addWorksheet('A');
  const b = writer.addWorksheet('B');
  a.getRow(1).getCell(1).value = 'first';
  a.getRow(1).commit();
  assert.throws(() => a.getRow(1));
  b.getRow(1).getCell(3).value = 'other';
  b.getRow(1).commit();
  a.getRow(4).getCell(2).value = { formula: '1+1', result: 2 };
  a.getRow(4).commit();
  a.commit();
  b.commit();
  await writer.commit();
  const bytes = writer.stream.read();
  assert.equal(bytes[8], 0);
  const files = unzipSync(bytes);
  assert.match(strFromU8(files['xl/sharedStrings.xml']), /first/);
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet('A').getCell('B4').result, 2);
  assert.equal(copy.getWorksheet('B').getCell('C1').value, 'other');
});

test('stream writer honors writable backpressure and reports sink errors', async () => {
  const writer = Writer({
    stream: new Writable({
      highWaterMark: 1,
      write(_c, _e, cb) {
        setTimeout(cb, 2);
      },
    }),
  });
  const sheet = writer.addWorksheet('Slow');
  sheet.addRow(['value']).commit();
  sheet.commit();
  await writer.commit();
  const failed = Writer({
    stream: new Writable({
      write(_c, _e, cb) {
        cb(new Error('sink failed'));
      },
    }),
  });
  failed.addWorksheet('Bad').addRow(['x']).commit();
  await assert.rejects(failed.commit(), /sink failed/);
});

import { mkdtemp, rm, readFile, readdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';

test('filename writer spills large sheets, accepts sequential commits and preserves rich metadata', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'writer-'));
  try {
    const filename = join(dir, 'result.xlsx');
    const w = Writer({
      filename,
      useStyles: true,
      zip: { comment: 'example', zlib: { level: 2 } },
    });
    const sheet = w.addWorksheet('Sales', { views: [{ state: 'frozen', ySplit: 1 }] });
    sheet.columns = [
      { header: 'User', key: 'user', width: 20 },
      { header: 'Units', key: 'units' },
    ];
    sheet.getCell('C1').note = 'Header';
    sheet.getCell('C2').value = { text: 'Link', hyperlink: 'https://example.org/' };
    sheet.getCell('A2').value = '梅';
    sheet.getCell('A2').font = { bold: true };
    sheet.getCell('B2').value = 3;
    sheet.fillFormula('D2:D4', 'B2*2', [6, 8, 10]);
    sheet.mergeCells('F2:G3');
    sheet.getCell('F2').value = 'Title';
    const r = sheet.getRow(2);
    r.commit();
    r.commit();
    assert.equal(sheet.findRow(1), undefined);
    assert.equal(sheet.findRow(2), undefined);
    assert.throws(() => sheet.getCell('A2'));
    sheet.getRow(3).getCell(2).value = 4;
    sheet.getRow(4).getCell(2).value = 5;
    sheet.getRow(4).commit();
    for (let i = 5; i <= 2005; i++) sheet.addRow(['line ' + i, i]).commit();
    sheet.commit();
    assert.throws(() => sheet.addRow(['late']));
    for (const method of [
      'addCore',
      'addContentTypes',
      'addStyles',
      'addThemes',
      'addApp',
      'addSharedStrings',
      'addOfficeRels',
      'addWorkbookRels',
      'addWorkbook',
    ])
      await w[method]();
    await w.commit();
    await w.commit();
    const data = await readFile(filename);
    assert.equal(data[8], 8);
    assert.equal(data.subarray(-7).toString(), 'example');
    const copy = await new Workbook().xlsx.readFile(filename);
    const s = copy.getWorksheet();
    assert.equal(s.getCell('A2005').value, 'line 2005');
    assert.equal(s.getCell('C2').hyperlink, 'https://example.org/');
    assert.equal(s.getCell('C1').note, 'Header');
    assert.equal(s.getCell('G3').master.address, 'F2');
    assert.equal(s.getCell('D4').formula, 'B4*2');
    assert.equal(s.getCell('D4').result, 10);
    assert.equal(s.getCell('A2').font.bold, true);
    assert.equal(s.getColumn(1).width, 20);
    assert.equal(s.views[0].ySplit, 1);
    assert.deepEqual(await readdir(dir), ['result.xlsx']);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('default inline strings, no applied styles, dates, and idempotent completion', async () => {
  const w = Writer(),
    s = w.addWorksheet('Test');
  const row = s.addRow([new Date('2024-12-01T00:00:00Z'), ' text ']);
  row.getCell(2).font = { bold: true };
  await Promise.all([w.commit(), w.commit()]);
  const bytes = w.stream.read();
  const files = unzipSync(bytes);
  assert.equal(files['xl/sharedStrings.xml'], undefined);
  const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(sheet.getCell('A1').value.toISOString(), '2024-12-01T00:00:00.000Z');
  assert.equal(sheet.getCell('B1').value, ' text ');
  assert.equal(sheet.getCell('B1').font, undefined);
  assert.throws(() => w.addWorksheet());
});

test('streaming cancellation rejects pending backpressure and cleans up committed sheets', async () => {
  const controller = new AbortController();
  let notify;
  const first = new Promise((resolve) => {
    notify = resolve;
  });
  const sink = new Writable({
    highWaterMark: 1,
    write() {
      notify();
    },
  });
  const w = Writer({ stream: sink, signal: controller.signal });
  const s = w.addWorksheet();
  for (let i = 0; i < 100; i++) s.addRow(['x'.repeat(1000)]).commit();
  const pending = w.commit();
  await first;
  controller.abort(new Error('stop stream'));
  await assert.rejects(pending, /stop stream/);
  assert.ok(sink.destroyed);
  assert.throws(() => w.addWorksheet());
  await w[Symbol.asyncDispose]();
});

test('invalid options and unsupported formula followers fail without publishing a ZIP', async () => {
  assert.throws(() => Writer({ zip: { forceZip64: 'yes' } }), /forceZip64/);
  assert.throws(() => Writer({ zip: { forceZip64: true, zlib: { level: 11 } } }), /level/);
  assert.throws(
    () => Writer({ zip: { forceZip64: true, comment: '梅'.repeat(21846) } }),
    /comment/,
  );
  assert.throws(() => Writer({ zip: { zlib: { level: 11 } } }));
  const w = Writer();
  const s = w.addWorksheet();
  s.getCell('A1').value = { sharedFormula: 'A2' };
  assert.throws(() => s.getRow(1).commit(), /shared formula/);
  await assert.rejects(w.commit(), /shared formula/);
});

test('writer detects early close and errors between commits', async () => {
  const sink = new Writable({
    highWaterMark: 1,
    write() {
      this.destroy();
    },
  });
  const writer = Writer({ stream: sink });
  writer.addWorksheet().addRow(['row']).commit();
  await assert.rejects(writer.commit(), /closed/);
  const w = Writer();
  const s = w.addWorksheet();
  const r = s.addRow([1]);
  r.commit();
  w.abort();
  assert.throws(() => s.addRow(['late']));
  await assert.rejects(w.commit(), { name: 'AbortError' });
});

test('addMedia snapshots pending files before sheets, without duplicating ZIP entries', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'stream-media-'));
  const writer = Writer();
  try {
    const png = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
      'base64',
    );
    const filename = join(dir, 'picture.png');
    await writeFile(filename, png);
    const id = writer.addImage({ filename, extension: 'png' });
    assert.equal(writer.media[id].name, 'image0.png');
    assert.equal(writer.getImage(id).filename, filename);
    for (const result of await Promise.all([writer.addMedia(), writer.addMedia()])) {
      assert.equal(result.length, 1);
      assert.equal(result[0], writer.zip);
    }
    await rm(filename);
    const sheet = writer.addWorksheet('Report');
    sheet.addBackgroundImage(id);
    const second = writer.addImage({ base64: png.toString('base64'), extension: 'png' });
    sheet.addImage(second, 'B1:C2');
    sheet.addRow(['item']).commit();
    const handles = await writer.addMedia();
    assert.equal(handles.length, 2);
    assert.ok(handles.every((handle) => handle === writer.zip));
    sheet.addRow(['second']).commit();
    await writer.commit();
    const bytes = writer.stream.read();
    const files = unzipSync(bytes);
    assert.deepEqual(
      Object.keys(files)
        .filter((name) => name.startsWith('xl/media/'))
        .sort(),
      ['xl/media/image0.png', 'xl/media/image1.png'],
    );
    assert.deepEqual(Buffer.from(files['xl/media/image0.png']), png);
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet().getBackgroundImageId(), 0);
    assert.equal(copy.getWorksheet().getImages()[0].imageId, 1);
    assert.equal(copy.getWorksheet().getCell('A2').value, 'second');
    assert.throws(() => writer.addImage({ buffer: png, extension: 'png' }));
    await assert.rejects(writer.addMedia(), /finalized/);
  } finally {
    writer.abort();
    await rm(dir, { recursive: true, force: true });
  }
});
test('failed explicit media staging rejects future commits and releases spooled sheets', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'stream-media-'));
  const writer = Writer();
  try {
    const sheet = writer.addWorksheet();
    for (let i = 0; i < 100; i++) sheet.addRow(['x'.repeat(1024)]).commit();
    writer.addImage({ extension: 'png', filename: join(dir, 'missing.png') });
    await assert.rejects(writer.addMedia(), { code: 'ENOENT' });
    assert.throws(() => sheet.addRow(['late']));
    await assert.rejects(writer.commit(), { code: 'ENOENT' });
  } finally {
    writer.abort();
    await rm(dir, { recursive: true, force: true });
  }
});

test('traversal skips committed rows of a merge and never reopens a closed writer', async () => {
  const writer = Writer();
  const sheet = writer.addWorksheet();
  sheet.getCell('A1').value = 'anchor';
  sheet.mergeCells('A1:B4');
  sheet.getRow(2).commit();
  const seen = [];
  sheet.eachRow({ maxMergedCells: 4 }, (row) => {
    seen.push([row.number, row.getCell(2).value]);
    row.commit();
  });
  assert.deepEqual(seen, [
    [3, 'anchor'],
    [4, 'anchor'],
  ]);
  sheet.commit();
  sheet.eachRow(() => assert.fail('closed worksheet visited'));
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet().getCell('B4').value, 'anchor');
});

test('stream metadata defaults differ from document defaults and honor constructor options', async () => {
  const created = new Date('2024-01-01T12:30:00Z');
  const lastPrinted = new Date('2024-01-02T12:30:00Z');
  for (const options of [
    {},
    { creator: '', lastModifiedBy: '' },
    { creator: 'Ada', lastModifiedBy: '李', created, lastPrinted },
  ]) {
    const writer = Writer(options);
    assert.equal(writer.title, undefined);
    assert.equal(writer.company, undefined);
    assert.equal(writer.creator, options.creator || 'ExcelJS');
    assert.equal(writer.lastModifiedBy, options.lastModifiedBy || 'ExcelJS');
    assert.deepEqual(writer.modified, writer.created);
    writer.addWorksheet().addRow([2]).commit();
    await writer.commit();
    const bytes = writer.stream.read();
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.creator, writer.creator);
    assert.equal(copy.lastModifiedBy, writer.lastModifiedBy);
    assert.equal(copy.company, '');
    assert.equal(copy.manager, undefined);
    assert.equal(copy.title, undefined);
    if (options.created) {
      assert.deepEqual(copy.created, created);
      assert.deepEqual(copy.modified, created);
      assert.deepEqual(copy.lastPrinted, lastPrinted);
    }
  }
});

test('streaming metadata rejects invalid constructor options before opening the destination', () => {
  for (const options of [
    { creator: {} },
    { lastModifiedBy: ['Editor'] },
    { created: 'today' },
    { modified: new Date(NaN) },
    { lastPrinted: 1 },
  ])
    assert.throws(() => Writer(options), /metadata/i);
});

test('stream iteration can populate a pending gap and commit each visited row once', async () => {
  const writer = Writer();
  const sheet = writer.addWorksheet();
  sheet.getCell('A1').value = 'first';
  sheet.getCell('A5').value = 'last';
  const visits = [];
  sheet.eachRow((row, n) => {
    visits.push(n);
    if (n === 1) sheet.getCell('A3').value = 'middle';
    row.commit();
  });
  assert.deepEqual(visits, [1, 3, 5]);
  assert.equal(sheet.findRow(3), undefined);
  await writer.commit();
  const restored = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(restored.getWorksheet().getCell('A3').value, 'middle');
});

test('streaming shared strings distinguish rich runs with different text or formatting', async () => {
  const writer = Writer({ useSharedStrings: true, useStyles: true });
  const sheet = writer.addWorksheet('Runs');
  const text = (word, font) => ({ richText: [{ text: 'This is ' }, { text: word, font }] });
  const first = text('italic', { italic: true });
  const values = [first, text('bold', { bold: true }), text('italic', { bold: true }), first];
  for (const value of values) sheet.addRow([value]).commit();
  await writer.commit();
  const bytes = writer.stream.read();
  const files = unzipSync(bytes);
  const shared = strFromU8(files['xl/sharedStrings.xml']);
  assert.equal(shared.match(/<si>/g).length, 3);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  values.forEach((value, i) => assert.deepEqual(copy.getCell(i + 1, 1).value, value));
});

import { finished } from 'node:stream/promises';
import { writeRows } from './writer-examples.mjs';

test('memory read(0) drains remaining bytes after a prefix and empty reads stay binary', async () => {
  for (const prefix of [0, 4, 65537]) {
    const writer = Writer({ zip: { store: true } });
    const sheet = writer.addWorksheet('Memory');
    for (let n = 0; n < 100; n++) sheet.addRow([n, 'x'.repeat(1024)]).commit();
    await writer.commit();
    const source = writer.stream;
    const snapshot = source.toBuffer();
    assert.ok(snapshot.length > prefix);
    const header = prefix ? source.read(prefix) : Buffer.alloc(0);
    for (const invalid of [-1, 1.5, NaN, Infinity, '0', null])
      assert.throws(() => source.read(invalid), RangeError);
    const remaining = source.read(0);
    assert.ok(Buffer.isBuffer(remaining));
    assert.equal(remaining.length, snapshot.length - prefix);
    assert.ok(Buffer.concat([header, remaining]).equals(snapshot));
    assert.equal(source.read(0).length, 0);
    assert.equal(source.read().length, 0);
    assert.equal(source.toBuffer(), null);
  }
});

test('memory read(0) consumes only bytes available at each readable event', async () => {
  const writer = Writer();
  const source = writer.stream;
  assert.equal(source.read(0).length, 0);
  const chunks = [];
  source.on('readable', () => {
    chunks.push(source.read(0));
    assert.equal(source.read(0).length, 0);
  });
  writer.addWorksheet('Events').addRow(['complete']).commit();
  await writer.commit();
  assert.equal(source.read().length, 0);
  const saved = await new Workbook().xlsx.load(Buffer.concat(chunks));
  assert.equal(saved.getWorksheet('Events').getCell('A1').value, 'complete');
});

test(
  'in-memory output honors sized reads, snapshots and a late slow pipe',
  { timeout: 5000 },
  async () => {
    const writer = Writer({ zip: { store: true } });
    const sheet = writer.addWorksheet();
    for (let i = 0; i < 180; i++) sheet.addRow(['x'.repeat(1500)]).commit();
    await writer.commit();
    const source = writer.stream;
    const snapshot = source.toBuffer();
    assert.deepEqual(source.toBuffer(), snapshot);
    const header = source.read(4);
    assert.equal(header.length, 4);
    assert.deepEqual([...header], [80, 75, 3, 4]);
    assert.ok(source.toBuffer().equals(snapshot.subarray(4)));
    const chunks = [header];
    const target = new Writable({
      highWaterMark: 1,
      write(chunk, _enc, done) {
        chunks.push(chunk);
        setImmediate(done);
      },
    });
    const complete = finished(target, { cleanup: true });
    assert.equal(source.pipe(target), target);
    await complete;
    assert.ok(Buffer.concat(chunks).equals(snapshot));
    assert.equal(source.read().length, 0);
    assert.equal(source.toBuffer(), null);
  },
);

test(
  'memory pipes can detach before commit or leave the destination open',
  { timeout: 5000 },
  async () => {
    const writer = Writer({ useSharedStrings: true, useStyles: true });
    writeRows(writer);
    const chunks = [];
    const sink = new Writable({
      write(chunk, _enc, done) {
        chunks.push(chunk);
        done();
      },
    });
    const unused = new Writable({
      write() {
        assert.fail('detached sink');
      },
    });
    writer.stream.pipe(unused);
    writer.stream.unpipe(unused);
    const detached = new Promise((resolve) => sink.once('unpipe', resolve));
    writer.stream.pipe(sink, { end: false });
    await writer.commit();
    await detached;
    assert.equal(sink.writableEnded, false);
    sink.end();
    unused.end();
    const book = await new Workbook().xlsx.load(Buffer.concat(chunks));
    assert.equal(book.getWorksheet('Merged').getCell('B2').value, 'I am merged');
  },
);

test(
  'memory pipe errors reach the destination and release the source',
  { timeout: 5000 },
  async () => {
    const writer = Writer();
    writeRows(writer);
    const sink = new Writable({
      write(_chunk, _enc, done) {
        done(new Error('pipe destination failed'));
      },
    });
    const failure = assert.rejects(finished(sink, { cleanup: true }), /pipe destination failed/);
    writer.stream.pipe(sink);
    await writer.commit();
    await failure;
    assert.equal(sink.listenerCount('drain'), 0);
  },
);

test('removing the only pipe before commit keeps every byte available for reading', async () => {
  const writer = Writer();
  writeRows(writer);
  const sink = new Writable({
    write() {
      assert.fail('unexpected bytes');
    },
  });
  writer.stream.pipe(sink);
  writer.stream.unpipe(sink);
  await writer.commit();
  assert.throws(() => writer.stream.read(-1), RangeError);
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet('Pending').getCell('A1').value, 'Last');
  sink.end();
});

test('aborting the memory writer detaches a waiting destination', async () => {
  const writer = Writer();
  const sink = new Writable({
    write() {
      assert.fail('unexpected bytes');
    },
  });
  writer.stream.pipe(sink);
  writer.abort();
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(sink.listenerCount('drain'), 0);
  assert.equal(sink.listenerCount('unpipe'), 0);
  sink.end();
});

test('pending shared cells still translate a committed master without keeping its row', async () => {
  const writer = Writer();
  const a = writer.addWorksheet('First'),
    b = writer.addWorksheet('Second');
  a.fillFormula('B2:C4', 'A1+$A$1', (r, c) => 10 * r + c);
  b.fillFormula('B2:C4', 'SUM(A1:B1)', [1, 2, 3, 4, 5, 6]);
  const first = a.getCell('B2');
  a.getRow(2).commit();
  b.getRow(2).commit();
  first.value = { formula: '1+1', result: 2 };
  assert.equal(a.findRow(2), undefined);
  assert.equal(a.getCell('C4').formula, 'B3+$A$1');
  assert.equal(b.getCell('C4').formula, 'SUM(B3:C3)');
  assert.equal(a.getCell('C4').result, 43);
  a.getRow(3).commit();
  assert.equal(a.getCell('C4').formula, 'B3+$A$1');
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet('First').getCell('C4').formula, 'B3+$A$1');
  assert.equal(copy.getWorksheet('Second').getCell('C4').formula, 'SUM(B3:C3)');
});

test('new followers resolve released master text until the sheet closes or writing aborts', async () => {
  for (const abort of [false, true]) {
    const writer = Writer(),
      sheet = writer.addWorksheet();
    sheet.getCell('A2').value = { formula: 'A1+1', shareType: 'shared', ref: 'A2:A4', result: 2 };
    sheet.getRow(2).commit();
    const cell = sheet.getCell('A4');
    cell.value = { sharedFormula: 'A2', result: 4 };
    assert.equal(cell.formula, 'A3+1');
    assert.equal(sheet.findRow(2), undefined);
    if (abort) writer.abort();
    else sheet.commit();
    assert.equal(cell.formula, undefined);
    if (!abort) await writer.commit();
  }
});

test('forced ZIP64 preserves the entries and points to the original directory', async (t) => {
  t.mock.timers.enable({ apis: ['Date'], now: new Date('2024-01-01T12:34:56Z') });
  async function write(zip) {
    const writer = Writer({ created: new Date('2024-01-01T00:00:00Z'), zip });
    writer.addWorksheet('First').addRow(['first', 1]).commit();
    writer.addWorksheet('Last').addRow(['last', 2]).commit();
    await writer.commit();
    return Buffer.from(writer.stream.read());
  }
  const ordinary = await write({});
  assert.deepEqual(await write({ forceZip64: false }), ordinary);
  const end = ordinary.length - 22;
  const count = ordinary.readUInt16LE(end + 10);
  const size = ordinary.readUInt32LE(end + 12);
  const start = ordinary.readUInt32LE(end + 16);
  assert.equal(start + size, end);
  const comment = 'Reçu 梅';
  const forced = await write({ forceZip64: true, comment });
  assert.deepEqual(forced.subarray(0, end), ordinary.subarray(0, end));
  assert.equal(forced.readUInt32LE(end), 0x06064b50);
  assert.equal(forced.readBigUInt64LE(end + 4), 44n);
  assert.equal(forced.readUInt16LE(end + 14), 45);
  assert.equal(forced.readBigUInt64LE(end + 16), 0n);
  for (const [offset, value] of [
    [24, count],
    [32, count],
    [40, size],
    [48, start],
  ])
    assert.equal(forced.readBigUInt64LE(end + offset), BigInt(value));
  const locator = end + 56;
  assert.equal(forced.readUInt32LE(locator), 0x07064b50);
  assert.equal(forced.readUInt32LE(locator + 4), 0);
  assert.equal(forced.readBigUInt64LE(locator + 8), BigInt(end));
  assert.equal(forced.readUInt32LE(locator + 16), 1);
  const classic = locator + 20;
  assert.equal(forced.readUInt32LE(classic), 0x06054b50);
  assert.deepEqual(forced.subarray(classic + 8, classic + 20), Buffer.alloc(12, 0xff));
  assert.equal(forced.readUInt16LE(classic + 20), Buffer.byteLength(comment));
  assert.equal(forced.toString('utf8', classic + 22), comment);
  const loaded = await new Workbook().xlsx.load(forced);
  assert.equal(loaded.getWorksheet('Last').getCell('B1').value, 2);
});

test('level zero keeps DEFLATE only when ZIP64 is forced without explicit STORE', async () => {
  for (const [options, method] of [
    [{}, 0],
    [{ forceZip64: true }, 8],
    [{ forceZip64: true, store: true }, 0],
  ]) {
    const writer = Writer({ zip: { ...options, zlib: { level: 0 } } });
    writer.addWorksheet('Level').addRow([1]).commit();
    await writer.commit();
    const bytes = writer.stream.read();
    assert.equal(bytes.readUInt16LE(8), method);
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet().getCell('A1').value, 1);
  }
});

test('native zlib settings are applied, snapshotted and readable across a spilled worksheet', async () => {
  async function exportRows(strategy) {
    const chunks = [];
    const sink = new Writable({
      highWaterMark: 1,
      write(chunk, _, done) {
        chunks.push(chunk);
        setImmediate(done);
      },
    });
    const zlib = { strategy, level: 3, windowBits: 13, chunkSize: 2048, memLevel: 5 };
    const writer = Writer({ stream: sink, zip: { zlib }, created: new Date('2024-01-01') });
    zlib.strategy = 1;
    zlib.windowBits = 99;
    const sheet = writer.addWorksheet('Numbers');
    for (let row = 1; row <= 1800; row++) sheet.addRow(['identifier'.repeat(10), row]).commit();
    await writer.commit();
    return Buffer.concat(chunks);
  }
  const normal = await exportRows(0);
  const huffman = await exportRows(2);
  assert.ok(huffman.length > normal.length);
  for (const bytes of [normal, huffman]) {
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet('Numbers').getCell('B1800').value, 1800);
  }
});

test('streaming zlib options reject incomplete or invalid output before opening a file', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'invalid-compression-'));
  const filename = join(folder, 'archive.xlsx');
  try {
    for (const [key, value] of [
      ['strategy', 5],
      ['strategy', -1],
      ['chunkSize', 63],
      ['chunkSize', Infinity],
      ['windowBits', 7],
      ['windowBits', 16],
      ['memLevel', 0],
      ['memLevel', 10],
      ['memLevel', 4.5],
      ['flush', 4],
      ['flush', 6],
      ['finishFlush', 2],
      ['dictionary', new Uint8Array([1])],
      ['dictionary', {}],
      ['invalid', 1],
    ]) {
      assert.throws(() => Writer({ filename, zip: { zlib: { [key]: value } } }), new RegExp(key));
    }
    assert.deepEqual(await readdir(folder), []);
  } finally {
    await rm(folder, { recursive: true, force: true });
  }
});

test('native zlib finishes empty dictionaries and flush modes without truncated entries', async () => {
  for (const flush of [0, 1, 2, 3, 5]) {
    const writer = Writer({
      zip: {
        zlib: {
          flush,
          finishFlush: 4,
          dictionary: new ArrayBuffer(0),
          windowBits: 8,
          memLevel: 1,
          chunkSize: 64,
        },
      },
    });
    writer.addWorksheet().addRow(['flush', flush]).commit();
    await writer.commit();
    const book = await new Workbook().xlsx.load(writer.stream.read());
    assert.equal(book.getWorksheet().getCell('B1').value, flush);
  }
});

test('native zlib preserves cancellation and sink failures through backpressure', async () => {
  for (const abort of [true, false]) {
    const controller = new AbortController();
    const reason = new Error(
      abort ? 'cancelled during compression' : 'write failed during compression',
    );
    let writes = 0;
    const sink = new Writable({
      highWaterMark: 1,
      write(_chunk, _encoding, done) {
        if (++writes === 2) {
          if (abort) controller.abort(reason);
          else done(reason);
        } else done();
      },
    });
    const writer = Writer({
      stream: sink,
      signal: controller.signal,
      zip: { zlib: { strategy: 2, chunkSize: 128 } },
    });
    writer.addWorksheet().addRow(['test']).commit();
    await assert.rejects(writer.commit(), (error) => error === reason);
    assert.equal(sink.destroyed, true);
    assert.equal(writes, 2);
  }
});

function zipClock(bytes, offset) {
  const stamp = bytes.readUInt32LE(offset);
  return [
    1980 + (stamp >>> 25),
    (stamp >>> 21) & 15,
    (stamp >>> 16) & 31,
    (stamp >>> 11) & 31,
    (stamp >>> 5) & 63,
    (stamp & 31) * 2,
  ];
}

test('streaming entry timestamps use UTC by default, independent of document metadata', async (t) => {
  t.mock.timers.enable({ apis: ['Date'], now: new Date('2024-03-10T02:30:05Z') });
  for (const zip of [
    {},
    { forceLocalTime: false, store: true },
    { forceZip64: true, zlib: { strategy: 1 } },
  ]) {
    const writer = Writer({ zip, created: new Date('1999-01-02T03:04:05Z') });
    writer.addWorksheet().addRow([42]).commit();
    await writer.commit();
    const bytes = writer.stream.read();
    const end = bytes.length - 22;
    const directory = zip.forceZip64
      ? Number(bytes.readBigUInt64LE(end - 76 + 48))
      : bytes.readUInt32LE(end + 16);
    assert.deepEqual(zipClock(bytes, 10), [2024, 3, 10, 2, 30, 4]);
    assert.deepEqual(zipClock(bytes, directory + 12), zipClock(bytes, 10));
    const book = await new Workbook().xlsx.load(bytes);
    assert.equal(book.created.toISOString(), '1999-01-02T03:04:05.000Z');
  }
});

test('streaming local file time uses the selected clock at export and checks the flag', async (t) => {
  t.mock.timers.enable({ apis: ['Date'], now: new Date(2024, 0, 1, 12) });
  assert.throws(() => Writer({ zip: { forceLocalTime: 'false' } }), /forceLocalTime/);
  const zip = { forceLocalTime: true };
  const writer = Writer({ zip });
  zip.forceLocalTime = false;
  writer.addWorksheet().addRow([1]).commit();
  t.mock.timers.setTime(new Date(2024, 6, 19, 18, 27, 33).getTime());
  await writer.commit();
  assert.deepEqual(zipClock(writer.stream.read(), 10), [2024, 7, 19, 18, 27, 32]);
});

test('each ZIP directory time matches its own header when the clock advances during output', async (t) => {
  t.mock.timers.enable({ apis: ['Date'], now: new Date('2024-12-31T23:59:59Z') });
  const chunks = [];
  const writer = Writer({
    stream: new Writable({
      write(bytes, _, done) {
        chunks.push(bytes);
        if (chunks.length === 1) t.mock.timers.setTime(Date.parse('2025-01-01T00:00:02Z'));
        done();
      },
    }),
  });
  writer.addWorksheet('Times').addRow([1]).commit();
  await writer.commit();
  const bytes = Buffer.concat(chunks);
  const directory = bytes.readUInt32LE(bytes.length - 6);
  const second =
    directory +
    46 +
    bytes.readUInt16LE(directory + 28) +
    bytes.readUInt16LE(directory + 30) +
    bytes.readUInt16LE(directory + 32);
  for (const [index, expected] of [
    [directory, [2024, 12, 31, 23, 59, 58]],
    [second, [2025, 1, 1, 0, 0, 2]],
  ]) {
    assert.deepEqual(zipClock(bytes, index + 12), expected);
    assert.deepEqual(zipClock(bytes, bytes.readUInt32LE(index + 42) + 10), expected);
  }
});

test('per-sheet string storage overrides use a single shared table and preserve the default', async () => {
  for (const useSharedStrings of [false, true]) {
    const writer = Writer({ useSharedStrings });
    const modes = [true, false, useSharedStrings, true];
    const sheets = [
      writer.addWorksheet('First', { useSharedStrings: true }),
      writer.addWorksheet('Inline', { useSharedStrings: false }),
      writer.addWorksheet('Default'),
      writer.addWorksheet('Last', { useSharedStrings: true }),
    ];
    for (const index of [1, 3, 2, 0]) sheets[index].addRow(['repeat', 'row' + index]).commit();
    await writer.commit();
    const bytes = writer.stream.read();
    const files = unzipSync(bytes);
    const shared = strFromU8(files['xl/sharedStrings.xml']);
    assert.match(
      shared,
      useSharedStrings ? /count="6" uniqueCount="4"/ : /count="4" uniqueCount="3"/,
    );
    assert.ok(!shared.includes('row1'));
    assert.equal(shared.includes('row2'), useSharedStrings);
    const copy = await new Workbook().xlsx.load(bytes);
    for (const [index, mode] of modes.entries()) {
      const xml = strFromU8(files['xl/worksheets/sheet' + (index + 1) + '.xml']);
      assert.match(xml, mode ? /<c r="A1" t="s">/ : /<c r="A1" t="inlineStr">/);
      assert.equal(copy.worksheets[index].getCell('B1').value, 'row' + index);
    }
  }
});

test('streaming sheet options apply filters and legacy colors without mutating the options', async () => {
  const writer = Writer();
  const options = Object.freeze({
    tabColor: { argb: 'FF112233' },
    autoFilter: 'A1:B2',
    properties: Object.freeze({ defaultRowHeight: 20 }),
  });
  const first = writer.addWorksheet('First', options);
  const second = writer.addWorksheet('Second', {
    tabColor: { theme: 3 },
    properties: { tabColor: { theme: 4 } },
  });
  first.addRow(['one', 'two']).commit();
  second.addRow(['three']).commit();
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet('First').autoFilter, 'A1:B2');
  assert.equal(copy.getWorksheet('First').properties.defaultRowHeight, 20);
  assert.deepEqual(copy.getWorksheet('First').properties.tabColor, { argb: 'FF112233' });
  assert.deepEqual(copy.getWorksheet('Second').properties.tabColor, { theme: 4 });
});

test('invalid streaming options do not register sheets or enable an unused string table', async () => {
  const writer = Writer({ useSharedStrings: true });
  for (const invalid of [
    { useSharedStrings: 'yes' },
    { useSharedStrings: 2 },
    { tabColor: { indexed: 256 } },
    { autoFilter: 'A0:B1' },
  ])
    assert.throws(() => writer.addWorksheet('Bad', invalid));
  assert.equal(writer.nextId, 1);
  writer.addWorksheet('Only', { useSharedStrings: false }).addRow(['single']).commit();
  await writer.commit();
  assert.equal(unzipSync(writer.stream.read())['xl/sharedStrings.xml'], undefined);
});

test('live string storage settings apply to pending commits and newly created sheets only', async () => {
  const writer = Writer();
  const first = writer.addWorksheet('First');
  assert.equal(writer.useSharedStrings, false);
  writer.useSharedStrings = true;
  const second = writer.addWorksheet('Second');
  writer.useSharedStrings = false;
  assert.equal(first.useSharedStrings, false);
  assert.equal(second.useSharedStrings, true);
  for (const target of [writer, first]) {
    for (const [value, expected] of [
      [1, true],
      [0, false],
      [true, true],
      [null, false],
      [1, true],
      [undefined, false],
    ]) {
      target.useSharedStrings = value;
      assert.equal(target.useSharedStrings, expected);
    }
    for (const invalid of [2, 'false'])
      assert.throws(() => {
        target.useSharedStrings = invalid;
      }, TypeError);
    assert.equal(target.useSharedStrings, false);
  }
  first.addRow(['one']).commit();
  first.addRow(['two']);
  const pending = first.addRow(['three']);
  first.useSharedStrings = true;
  pending.commit();
  first.useSharedStrings = false;
  first.addRow(['four']).commit();
  second.addRow(['two']).commit();
  await writer.commit();
  const bytes = writer.stream.read();
  const files = unzipSync(bytes);
  const sst = strFromU8(files['xl/sharedStrings.xml']);
  assert.match(sst, /count="3" uniqueCount="2"/);
  assert.doesNotMatch(sst, />one<|>four</);
  const body = strFromU8(files['xl/worksheets/sheet1.xml']);
  assert.deepEqual(
    [...body.matchAll(/<c r="A\d+" t="(\w+)"/g)].map((m) => m[1]),
    ['inlineStr', 's', 's', 'inlineStr'],
  );
  const copy = await new Workbook().xlsx.load(bytes);
  assert.deepEqual(copy.getWorksheet('First').getColumn(1).values.slice(1), [
    'one',
    'two',
    'three',
    'four',
  ]);
});

test('unused string tables are omitted from streaming parts and relationships', async () => {
  const writer = Writer({ useSharedStrings: true });
  writer.addWorksheet('Numbers').addRow([1, 2]).commit();
  const sheet = writer.addWorksheet('Inline');
  sheet.addRow(['one']);
  sheet.useSharedStrings = false;
  await writer.commit();
  const files = unzipSync(writer.stream.read());
  assert.equal(files['xl/sharedStrings.xml'], undefined);
  for (const part of ['xl/_rels/workbook.xml.rels', '[Content_Types].xml'])
    assert.doesNotMatch(strFromU8(files[part]), /sharedStrings/);
});

test('streaming status tracks successful row and sheet commits independently from cleanup', async () => {
  const writer = Writer();
  const status = (sheet) => [sheet.startedData, sheet.hasComments, sheet.committed];
  const empty = writer.addWorksheet('Empty');
  const data = writer.addWorksheet('Data');
  const row = data.addRow(['Heading']);
  assert.deepEqual(status(data), [false, false, false]);
  row.commit();
  assert.deepEqual(status(data), [true, false, false]);
  const withNote = data.addRow([1]);
  withNote.getCell(1).note = 'Review';
  assert.equal(data.hasComments, false);
  withNote.commit();
  assert.deepEqual(status(data), [true, true, false]);
  data.commit();
  data.commit();
  assert.deepEqual(status(data), [true, true, true]);
  await writer.commit();
  assert.deepEqual(status(empty), [false, false, true]);
  assert.deepEqual(status(data), [true, true, true]);
  const aborted = Writer();
  const uncommitted = aborted.addWorksheet('Pending');
  uncommitted.addRow([1]);
  aborted.abort();
  assert.deepEqual(status(uncommitted), [false, false, false]);
});

test('streaming worksheet relationship IDs follow emitted strings and match both workbook parts', async () => {
  for (const [useSharedStrings, value, first] of [
    [false, 'text', 3],
    [true, 12, 3],
    [true, 'text', 4],
  ]) {
    const writer = Writer({ useSharedStrings });
    const sheet = writer.addWorksheet('First');
    const second = writer.addWorksheet('Second');
    sheet.addRow([value]).commit();
    sheet.commit();
    assert.equal(sheet.rId, undefined);
    await writer.addStyles();
    assert.equal(sheet.rId, undefined);
    await writer.addWorkbookRels();
    assert.equal(sheet.rId, 'rId' + first);
    assert.equal(second.rId, 'rId' + (first + 1));
    await writer.commit();
    const files = unzipSync(writer.stream.read());
    const workbook = strFromU8(files['xl/workbook.xml']);
    const rels = strFromU8(files['xl/_rels/workbook.xml.rels']);
    for (const tab of [sheet, second]) {
      assert.ok(workbook.includes('r:id="' + tab.rId + '"'));
      assert.match(
        rels,
        new RegExp('Id="' + tab.rId + '"[^>]+Target="worksheets/sheet' + tab.id + '.xml"'),
      );
    }
  }
});

test('streaming conditional formatting exposes validated groups and priorities at sheet commit', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Groups');
  const view = sheet.conditionalFormatting;
  const rule = (priority) => ({ type: 'expression', formulae: ['A1>0'], priority });
  sheet.addConditionalFormatting({ ref: 'A1:A3', rules: [rule(), rule(2147483647)] });
  sheet.addConditionalFormatting({ ref: 'B2', rules: [rule()] });
  sheet.addConditionalFormatting({ ref: 'C3', rules: [rule(1), rule()] });
  sheet.removeConditionalFormatting(1);
  assert.deepEqual(
    view.map((g) => g.ref),
    ['A1:A3', 'C3'],
  );
  view.push({ ref: 'D1', rules: [rule()] });
  assert.equal(sheet.conditionalFormatting.at(-1).ref, 'D1');
  view.pop();
  assert.equal(view[0].rules[0].priority, undefined);
  sheet.addRow([1]).commit();
  sheet.commit();
  const priorities = (groups) => groups.flatMap((group) => group.rules.map((r) => r.priority));
  assert.deepEqual(priorities(view), [2, 2147483647, 1, 3]);
  view[0].ref = 'Z9';
  view[0].rules[0].formulae[0] = 'FALSE';
  sheet.removeConditionalFormatting();
  assert.deepEqual(sheet.conditionalFormatting, []);
  sheet.addConditionalFormatting({ ref: 'D4', rules: [rule()] });
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  const saved = copy.getWorksheet().conditionalFormattings;
  assert.deepEqual(priorities(saved), priorities(view));
  assert.equal(saved[0].ref, 'A1:A3');
  assert.deepEqual(saved[0].rules[0].formulae, ['A1>0']);
});

test('shared string lookups stay live and count repeated references across committed rows', async () => {
  const writer = Writer({ useSharedStrings: true });
  const first = writer.addWorksheet('First');
  const other = writer.addWorksheet('Other', { useSharedStrings: false });
  const strings = writer.sharedStrings;
  const values = strings.values;
  assert.equal(strings.add('seed'), 0);
  assert.equal(strings.add('seed'), 0);
  first.addRow(['alpha', 'alpha', 'seed']);
  assert.deepEqual(values, ['seed']);
  other.addRow(['inline']).commit();
  first.getRow(1).commit();
  assert.equal(strings.totalRefs, 5);
  assert.equal(strings.count, 2);
  assert.equal(strings.getString(1), 'alpha');
  assert.equal(strings.getString(2), undefined);
  assert.equal(strings.getString(-1), undefined);
  assert.deepEqual(values, ['seed', 'alpha']);
  assert.throws(() => values.push('bad'), TypeError);
  assert.throws(() => strings.add('x'.repeat(32768)), RangeError);
  assert.throws(() => strings.add({ formula: '1+1' }), TypeError);
  assert.equal(strings.totalRefs, 5);
  await writer.commit();
  assert.equal(strings, writer.sharedStrings);
  assert.throws(() => strings.add('late'), /finalized/);
  const bytes = writer.stream.read();
  const xml = strFromU8(unzipSync(bytes)['xl/sharedStrings.xml']);
  assert.match(xml, /count="5" uniqueCount="2"/);
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet('First').getCell('C1').value, 'seed');
  assert.equal(copy.getWorksheet('Other').getCell('A1').value, 'inline');
});

test('registered rich strings are immutable, deduplicated and distinct from literal XML text', async () => {
  const writer = Writer({ useSharedStrings: true });
  const sheet = writer.addWorksheet();
  const strings = writer.sharedStrings;
  const label = { richText: [{ text: 'A&B', font: { bold: true } }] };
  const literal = '<r><t xml:space="preserve">A&amp;B</t></r>';
  assert.equal(strings.add(label), 0);
  label.richText[0].text = 'changed';
  assert.equal(strings.getString(0).richText[0].text, 'A&B');
  assert.throws(() => {
    strings.values[0].richText[0].text = 'changed';
  }, TypeError);
  assert.equal(strings.add('A&B'), 1);
  assert.equal(strings.add(literal), 2);
  assert.equal(strings.add({ richText: [{ text: 'A&B' }] }), 3);
  sheet.addRow([{ richText: [{ text: 'A&B', font: { bold: true } }] }, 'A&B', literal]).commit();
  assert.equal(strings.count, 4);
  assert.equal(strings.totalRefs, 7);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  const row = copy.getWorksheet().getRow(1);
  assert.equal(row.getCell(1).value.richText[0].font.bold, true);
  assert.equal(row.getCell(2).value, 'A&B');
  assert.equal(row.getCell(3).value, literal);
});

test('comment references track the first committed note per sheet and discard removed sheets', async () => {
  const writer = Writer();
  const first = writer.addWorksheet('First');
  const second = writer.addWorksheet('Second');
  const refs = writer.commentRefs;
  const ref = (id) => ({ commentName: 'comments' + id, vmlDrawing: 'vmlDrawing' + id });
  assert.deepEqual(refs, []);
  first.getCell('A1').note = 'one';
  second.getCell('B2').note = 'two';
  assert.deepEqual(refs, []);
  second.getRow(2).commit();
  first.getRow(1).commit();
  assert.deepEqual(refs, [ref(2), ref(1)]);
  first.getCell('B3').note = 'three';
  first.commit();
  assert.equal(refs.length, 2);
  assert.throws(() => {
    refs[0].commentName = 'bad';
  }, TypeError);
  assert.throws(() => refs.pop(), TypeError);
  writer.removeWorksheet(second.id);
  assert.deepEqual(refs, [ref(1)]);
  const replacement = writer.addWorksheet('Replacement');
  assert.equal(replacement.id, second.id);
  replacement.getCell('A1').note = 'new';
  await writer.commit();
  assert.deepEqual(refs, [ref(1), ref(2)]);
  const bytes = writer.stream.read();
  const parts = unzipSync(bytes);
  for (const item of refs) {
    assert.ok(parts['xl/' + item.commentName + '.xml']);
    assert.ok(parts['xl/drawings/' + item.vmlDrawing + '.vml']);
  }
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet('First').getCell('B3').note, 'three');
  assert.equal(copy.getWorksheet('Replacement').getCell('A1').note, 'new');
});

test('writer startup prepares the Office theme and package relationships without closing sheets', async () => {
  const writer = Writer();
  const ready = writer.promise;
  assert.ok(ready instanceof Promise);
  assert.equal(writer.promise, ready);
  assert.equal(writer.zipOptions, undefined);
  assert.deepEqual(await ready, [undefined, undefined]);
  const first = writer.addWorksheet('After startup');
  first.addRow(['first']);
  await ready;
  assert.equal(first.startedData, false);
  writer.addWorksheet('Second').addRow([2]).commit();
  await writer.commit();
  assert.equal(writer.promise, ready);
  const bytes = writer.stream.read();
  const files = unzipSync(bytes);
  assert.match(strFromU8(files['xl/theme/theme1.xml']), /4F81BD/);
  assert.match(strFromU8(files['_rels/.rels']), /Target="xl\/workbook.xml"/);
  assert.match(strFromU8(files['xl/_rels/workbook.xml.rels']), /Target="theme\/theme1.xml"/);
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet('Second').getCell('A1').value, 2);
  assert.match(copy.model.themes.theme1, /Cambria/);
});

test('custom and cleared writer themes take precedence over startup defaults', async () => {
  for (const clear of [false, true]) {
    const writer = Writer();
    await writer.promise;
    const theme1 =
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Custom"><a:themeElements><a:clrScheme/><a:fontScheme/><a:fmtScheme/></a:themeElements></a:theme>';
    writer.model = { ...writer.model, themes: { theme1 } };
    if (clear) writer.clearThemes();
    writer.addWorksheet().addRow(['data']);
    await writer.commit();
    const files = unzipSync(writer.stream.read());
    const theme = files['xl/theme/theme1.xml'];
    if (clear) assert.equal(theme, undefined);
    else assert.match(strFromU8(theme), /name="Custom"/);
    for (const part of ['xl/_rels/workbook.xml.rels', '[Content_Types].xml'])
      assert.equal(strFromU8(files[part]).includes('theme/theme1.xml'), !clear);
  }
});

test('writer ZIP settings are immutable snapshots of supported options and reflect level-zero storage', async () => {
  for (const [input, level, store] of [
    [{}, 1, false],
    [{ zlib: { level: 0 } }, 0, true],
    [{ zlib: { level: 0 }, forceZip64: true }, 0, false],
    [{ store: true }, 1, true],
    [{ forceLocalTime: true, zlib: { level: -1 } }, -1, false],
  ]) {
    const zip = structuredClone(input);
    const writer = Writer({ zip });
    const options = writer.zipOptions;
    assert.deepEqual(zip, input);
    assert.deepEqual(options, {
      comment: '',
      forceLocalTime: false,
      forceZip64: false,
      ...input,
      store,
      zlib: { level },
    });
    assert.throws(() => {
      options.store = !store;
    }, TypeError);
    assert.throws(() => {
      options.zlib.level = 9;
    }, TypeError);
    zip.store = !store;
    zip.zlib = { level: 9 };
    writer.addWorksheet().addRow(['test']);
    await writer.commit();
    assert.equal(writer.zipOptions, options);
    assert.equal(writer.stream.read()[8], store ? 0 : 8);
  }
  const zip = { comment: 'original', zlib: { strategy: 1, windowBits: 12 } };
  const writer = Writer({ zip });
  zip.zlib.windowBits = 15;
  zip.comment = 'new';
  assert.deepEqual(writer.zipOptions.zlib, { level: 1, strategy: 1, windowBits: 12 });
  assert.equal(writer.zipOptions.comment, 'original');
  writer.addWorksheet().addRow([1]);
  await writer.commit();
  assert.equal(writer.stream.read().subarray(-8).toString(), 'original');
  assert.throws(() => Writer({ zip: { store: 'bad' } }), /store/);
});

test('archive observers see complete parts, byte counts and independently writable copies', async () => {
  for (const zip of [{ store: true }, { forceZip64: true, zlib: { strategy: 1 } }, {}]) {
    const writer = Writer({ zip });
    const archive = writer.zip;
    assert.equal(archive.pointer(), 0);
    assert.deepEqual(await writer.addMedia(), []);
    const data = [],
      piped = [],
      entries = [],
      progress = [],
      done = [];
    const sink = new Writable({
      highWaterMark: 1,
      write(chunk, _encoding, cb) {
        piped.push(chunk);
        setImmediate(cb);
      },
    });
    assert.equal(archive.pipe(sink, { end: false }), sink);
    archive.on('data', (chunk) => {
      assert.ok(Buffer.isBuffer(chunk));
      data.push(Buffer.from(chunk));
      chunk.fill(0);
    });
    archive.on('entry', (entry) => {
      assert.equal(entry.type, 'file');
      assert.equal(entry.store, !!zip.store);
      entries.push(entry.name);
    });
    archive.on('progress', (p) => progress.push(p.entries));
    archive.on('finish', () => done.push('finish')).on('end', () => done.push('end'));
    writer.addWorksheet('Archive').addRow(['example']).commit();
    const complete = archive.finalize();
    assert.equal(complete, writer.commit());
    await complete;
    const bytes = writer.stream.read();
    assert.equal(archive.pointer(), bytes.length);
    assert.deepEqual(Buffer.concat(data), bytes);
    assert.deepEqual(Buffer.concat(piped), bytes);
    assert.deepEqual(entries, Object.keys(unzipSync(bytes)));
    assert.deepEqual(
      progress,
      entries.map((_, i) => ({ total: entries.length, processed: i + 1 })),
    );
    assert.deepEqual(done, ['finish', 'end']);
    assert.equal(sink.writableEnded, false);
    assert.equal(sink.listenerCount('error'), 0);
    assert.throws(() => archive.pipe(sink), /finalized/);
    sink.end();
  }
});

test('unpipe releases stalled archive copies without ending the destination', async () => {
  const writer = Writer();
  writer.addWorksheet('Rows').addRow([1]).commit();
  const waiting = Promise.withResolvers();
  const sink = new Writable({
    highWaterMark: 1,
    write() {
      waiting.resolve();
    },
  });
  writer.zip.pipe(sink);
  const committed = writer.commit();
  await waiting.promise;
  assert.equal(writer.zip.unpipe(sink), writer.zip);
  await committed;
  for (const key of ['drain', 'close', 'error']) assert.equal(sink.listenerCount(key), 0);
  assert.equal(sink.writableEnded, false);
  sink.destroy();
  assert.equal(writer.zip.pointer(), writer.stream.read().length);
});

test('secondary archive failures reject commit and notify observers once', async () => {
  const writer = Writer();
  const error = new Error('copy failed');
  const reasons = [];
  writer.zip.on('error', (e) => reasons.push(e));
  writer.zip.pipe(
    new Writable({
      highWaterMark: 1,
      write(_chunk, _encoding, cb) {
        cb(error);
      },
    }),
  );
  writer.addWorksheet('Rows').addRow([1]).commit();
  await assert.rejects(writer.commit(), (e) => e === error);
  assert.deepEqual(reasons, [error]);
  assert.equal(writer.stream.destroyed, true);
});

test('archive abort cancels blocked output and never reports a completed entry', async () => {
  const writer = Writer();
  writer.addWorksheet('Rows').addRow([1]).commit();
  const waiting = Promise.withResolvers();
  const sink = new Writable({
    highWaterMark: 1,
    write() {
      waiting.resolve();
    },
  });
  const events = [];
  writer.zip.pipe(sink);
  for (const name of ['entry', 'progress', 'finish', 'end'])
    writer.zip.on(name, () => events.push(name));
  const committed = writer.commit();
  await waiting.promise;
  assert.equal(writer.zip.abort(), writer.zip);
  await assert.rejects(committed, { name: 'AbortError' });
  assert.equal(sink.destroyed, true);
  assert.deepEqual(events, []);
});

test('archive pipes reject invalid destinations and handle closed sinks without hanging', async () => {
  const writer = Writer();
  assert.throws(() => writer.zip.pipe(undefined), TypeError);
  assert.throws(() => writer.zip.pipe({}), TypeError);
  const sink = new Writable({
    write(_chunk, _encoding, cb) {
      cb();
    },
  });
  sink.destroy();
  await new Promise((resolve) => sink.once('close', resolve));
  writer.zip.pipe(sink);
  writer.addWorksheet('Rows').addRow([1]).commit();
  await assert.rejects(writer.commit(), /closed/);
});

test('archive observer exceptions cancel both outputs without reporting success', async () => {
  const writer = Writer();
  const sink = new Writable({
    write(_chunk, _encoding, cb) {
      cb();
    },
  });
  writer.zip.pipe(sink);
  let finished = false;
  writer.zip.on('end', () => {
    finished = true;
  });
  writer.zip.on('entry', () => {
    throw new Error('observer failed');
  });
  writer.addWorksheet('Rows').addRow([1]).commit();
  await assert.rejects(writer.commit(), /observer failed/);
  assert.equal(finished, false);
  assert.ok(writer.stream.destroyed && sink.destroyed);
});

test('streaming insertion shifts whole merges before the first row commit', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Data');
  sheet.mergeCells('B2:C3');
  sheet.getCell('B2').value = 'master';
  sheet.getCell('B2').font = { bold: true };
  sheet.insertRow(2, [1, 'added']);
  sheet.getRow(2).commit();
  assert.throws(() => sheet.insertRow(3, [2]), /commit/);
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.getCell('B2').value, 'added');
  assert.equal(copy.getCell('C4').master.address, 'B3');
  assert.equal(copy.getCell('C4').value, 'master');
  assert.equal(copy.getCell('B3').font.bold, true);
});

test('duplicated streaming rows snapshot shared styles at each commit', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Copies');
  const first = sheet.addRow([1]);
  first.getCell(1).font = { size: 12 };
  sheet.duplicateRow(1, 2, true);
  first.commit();
  sheet.getCell('A2').font.size = 16;
  assert.equal(sheet.getCell('A3').font.size, 16);
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.getCell('A1').font.size, 12);
  assert.equal(copy.getCell('A2').font.size, 16);
  assert.equal(copy.getCell('A3').font.size, 16);
});

test('a streaming commit rejects an edited image with reversed corners', async () => {
  const writer = Writer({});
  const image = writer.addImage({ extension: 'png', base64: 'aW1hZ2U=' });
  const sheet = writer.addWorksheet('Images');
  sheet.addImage(image, 'A2:B3');
  sheet.getImages()[0].range.br.row = 0;
  await assert.rejects(writer.commit(), /rectangle/);
});

test('streaming rejects an invalid late conditional edit before closing the sheet', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Invalid');
  const groups = [{ ref: 'A1', rules: [{ type: 'expression', formulae: ['TRUE'] }] }];
  sheet.conditionalFormatting = groups;
  assert.equal(sheet.conditionalFormatting, groups);
  groups[0].rules[0].formulae.length = 0;
  assert.throws(() => sheet.commit(), /formula count/);
  assert.equal(sheet.committed, false);
  await assert.rejects(writer.commit(), /formula count/);
});

test('streaming checks picture links and dimensions when it writes the drawing', async () => {
  for (const invalid of ['link', 'size']) {
    const writer = Writer({});
    const id = writer.addImage({ extension: 'png', base64: 'aW1hZ2U=' });
    const sheet = writer.addWorksheet('Images');
    const ext = { width: 25, height: 15 };
    const hyperlinks = { hyperlink: 'https://example.org' };
    sheet.addImage(id, { tl: { col: 0, row: 0 }, ext, hyperlinks });
    sheet.commit();
    if (invalid === 'link') hyperlinks.hyperlink = '';
    else ext.width = NaN;
    await assert.rejects(writer.commit(), invalid === 'link' ? /nonempty link/ : /dimensions/);
  }
});

test('streaming media keeps live bytes until staging and isolates them afterwards', async () => {
  const writer = Writer({});
  const bytes = Buffer.from([1, 2, 3]);
  const id = writer.addImage({ buffer: bytes, extension: 'png' });
  const entry = writer.getImage(id);
  assert.equal(entry, writer.media[id]);
  assert.equal(entry.buffer, bytes);
  bytes[1] = 4;
  await writer.addMedia();
  bytes[2] = 5;
  entry.buffer = Buffer.from([6, 7, 8]);
  writer.addWorksheet().addBackgroundImage(id);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.deepEqual([...copy.getImage(0).buffer], [1, 4, 3]);
});

test('header and footer settings are frozen in the file when each sheet commits', async () => {
  const writer = Writer({});
  const first = writer.addWorksheet('First');
  const second = writer.addWorksheet('Second');
  const settings = { oddHeader: 'Before' };
  first.headerFooter = settings;
  second.headerFooter = settings;
  settings.oddHeader = 'First';
  first.commit();
  first.headerFooter.oddHeader = 'Second';
  second.commit();
  settings.oddHeader = 'Too late';
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet('First').headerFooter.oddHeader, 'First');
  assert.equal(copy.getWorksheet('Second').headerFooter.oddHeader, 'Second');
});

test('invalid header fields fail at sheet commit', async () => {
  const writer = Writer({});
  const sheet = writer.addWorksheet('Page');
  sheet.headerFooter.differentOddEven = 'true';
  assert.throws(() => sheet.commit(), TypeError);
  assert.equal(sheet.committed, false);
  await assert.rejects(writer.commit(), TypeError);
});

test('streaming captures fit at creation, page settings at sheet commit and print names last', async () => {
  const writer = Writer();
  const first = writer.addWorksheet('First', { pageSetup: { fitToPage: true } });
  const second = writer.addWorksheet('Second');
  const settings = {
    orientation: 'landscape',
    fitToWidth: 2,
    showGridLines: true,
    printArea: 'A1:B2',
  };
  first.pageSetup = second.pageSetup = settings;
  first.commit();
  settings.orientation = 'portrait';
  Object.defineProperty(settings, 'fitToPage', {
    get() {
      throw new Error('fit already captured');
    },
  });
  settings.fitToWidth = 4;
  second.commit();
  settings.fitToWidth = -1;
  settings.printArea = 'A1:C3';
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  for (const sheet of copy.worksheets) {
    const page = sheet.pageSetup;
    assert.equal(page.fitToPage, sheet.name === 'First');
    assert.equal(page.fitToWidth, sheet.name === 'First' ? 2 : 4);
    assert.equal(page.orientation, sheet.name === 'First' ? 'landscape' : 'portrait');
    assert.equal(page.showGridLines, true);
    assert.equal(page.printArea, 'A1:C3');
  }
});

test('sheet commit isolates filters, validation dates, protection and row breaks', async () => {
  const writer = Writer({});
  writer.properties.date1904 = true;
  const sheet = writer.addWorksheet('Dates');
  const end = { row: 2, column: 2 };
  sheet.autoFilter = { from: 'A1', to: end };
  sheet.addRow(['Dates']).addPageBreak(1, 2);
  const cutoff = new Date('2024-03-14T00:00:00Z');
  sheet.dataValidations.add('A2', { type: 'date', operator: 'greaterThan', formulae: [cutoff] });
  await sheet.protect('', { selectLockedCells: false });
  end.column = 3;
  sheet.rowBreaks[0].max = 2;
  sheet.commit();
  end.column = 4;
  sheet.rowBreaks.length = 0;
  sheet.dataValidations.remove('A2');
  sheet.unprotect();
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet('Dates');
  assert.equal(copy.autoFilter, 'A1:C2');
  assert.equal(copy.sheetProtection.sheet, true);
  assert.equal(copy.sheetProtection.selectLockedCells, false);
  assert.deepEqual(copy.rowBreaks, [{ id: 1, min: 0, max: 2, man: 1 }]);
  assert.deepEqual(copy.getCell('A2').dataValidation.formulae, [cutoff]);
});

test('invalid filter or break edits abort the streaming writer at sheet commit', async () => {
  for (const edit of [
    (sheet) => {
      sheet.autoFilter.to.row = 0;
    },
    (sheet) => {
      sheet.rowBreaks[0].max = -1;
    },
  ]) {
    const writer = Writer({});
    const sheet = writer.addWorksheet('Invalid');
    sheet.autoFilter = { from: 'A1', to: { row: 2, column: 2 } };
    sheet.addRow(['Title']).addPageBreak();
    edit(sheet);
    assert.throws(() => sheet.commit(), RangeError);
    assert.equal(sheet.committed, false);
    await assert.rejects(writer.commit(), RangeError);
  }
});

test('document saves sample filter endpoints and row break flags once per save', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Settings');
  let row = 2;
  let manual = 1;
  let rowReads = 0;
  let flagReads = 0;
  sheet.autoFilter = {
    from: 'A1',
    to: {
      column: 2,
      get row() {
        rowReads++;
        return row;
      },
    },
  };
  sheet.rowBreaks.push({
    id: 1,
    min: 0,
    max: 1,
    get man() {
      flagReads++;
      return manual;
    },
  });
  for (let i = 0; i < 2; i++) {
    rowReads = flagReads = 0;
    const bytes = await book.xlsx.writeBuffer();
    assert.equal(rowReads, 1);
    assert.equal(flagReads, 1);
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.ok(xml.includes('manualBreakCount="' + manual + '"'));
    const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.equal(copy.autoFilter, 'A1:B' + row);
    assert.equal(copy.rowBreaks[0].man, manual);
    row++;
    manual = 0;
  }
});

test('sheet commit fixes both the selected background and an absent background', async () => {
  const writer = Writer({});
  const first = writer.addImage({ extension: 'png', buffer: Buffer.of(1) });
  const next = writer.addImage({ extension: 'gif', buffer: Buffer.of(2) });
  const selected = writer.addWorksheet('Selected');
  const empty = writer.addWorksheet('Empty');
  selected.addBackgroundImage(first);
  selected.commit();
  empty.commit();
  selected.addBackgroundImage(next);
  empty.addBackgroundImage(first);
  assert.equal(selected.getBackgroundImageId(), next);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet('Selected').getBackgroundImageId(), first);
  assert.equal(copy.getWorksheet('Empty').getBackgroundImageId(), undefined);
});

test('streaming captures worksheet properties once at creation including nested colors', async () => {
  const writer = Writer();
  let reads = 0;
  const tabColor = {
    get argb() {
      reads++;
      return 'FFABCD00';
    },
  };
  const sheet = writer.addWorksheet('Report', {
    properties: {
      tabColor,
      defaultColWidth: 11,
      defaultRowHeight: 18,
      outlineProperties: { summaryBelow: true, summaryRight: true },
    },
  });
  assert.equal(reads, 1);
  sheet.properties.defaultColWidth = 14;
  sheet.properties.outlineProperties.summaryBelow = false;
  sheet.properties.defaultRowHeight = 22;
  sheet.addRow(['test']).commit();
  sheet.commit();
  sheet.properties.tabColor = { argb: 'invalid' };
  await writer.commit();
  assert.equal(reads, 1);
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.properties.defaultRowHeight, 18);
  assert.equal(copy.properties.defaultColWidth, 11);
  assert.equal(copy.properties.outlineProperties.summaryBelow, true);
  assert.equal(copy.properties.tabColor.argb, 'FFABCD00');
});

test('the first flushed row fixes column declarations while later rows inherit new styles', async () => {
  const writer = Writer({ useStyles: true });
  const first = writer.addWorksheet('First');
  const other = writer.addWorksheet('Pending');
  for (const sheet of [first, other]) {
    const column = sheet.getColumn(1);
    column.width = 12;
    column.outlineLevel = 1;
    column.numFmt = '0.00';
    sheet.addRow([1]);
  }
  first.getRow(1).commit();
  for (const sheet of [first, other]) {
    const column = sheet.getColumn(1);
    column.width = 24;
    column.outlineLevel = 2;
    column.hidden = true;
    column.numFmt = '0.000';
    sheet.addRow([2]);
  }
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  for (const sheet of copy.worksheets) {
    const early = sheet.name === 'First';
    const column = sheet.getColumn(1);
    assert.equal(column.width, early ? 12 : 24);
    assert.equal(column.outlineLevel, early ? 1 : 2);
    assert.equal(column.hidden, !early);
    assert.equal(column.numFmt, early ? '0.00' : '0.000');
    assert.equal(sheet.getCell('A1').numFmt, column.numFmt);
    assert.equal(sheet.getCell('A2').numFmt, '0.000');
  }
});

test('blank commits freeze column XML, including missing columns and disabled styles', async () => {
  const writer = Writer();
  const blank = writer.addWorksheet('Blank');
  const late = writer.addWorksheet('Late');
  const empty = writer.addWorksheet('Empty');
  blank.getColumn(1).width = 14;
  blank.getColumn(1).numFmt = '0.000';
  blank.getRow(1).commit();
  late.getRow(1).commit();
  blank.getColumn(1).width = 28;
  late.getColumn(1).width = 28;
  empty.getColumn(1).width = 28;
  await writer.commit();
  const files = unzipSync(writer.stream.read());
  const first = strFromU8(files['xl/worksheets/sheet1.xml']);
  assert.match(first, /<col [^>]*width="14"/);
  assert.doesNotMatch(first, /<col [^>]*style=/);
  for (const id of [2, 3])
    assert.doesNotMatch(strFromU8(files['xl/worksheets/sheet' + id + '.xml']), /<cols>/);
});

test('a sheet with no flushed rows keeps its default width and omits unused column definitions', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Empty', { properties: { defaultColWidth: 16 } });
  sheet.getColumn(2).width = 22;
  sheet.getColumn(2).font = { bold: true };
  sheet.commit();
  await writer.commit();
  const xml = strFromU8(unzipSync(writer.stream.read())['xl/worksheets/sheet1.xml']);
  assert.match(xml, /defaultColWidth="16"/);
  assert.doesNotMatch(xml, /<cols>/);
});

test('streaming row replacement above a merge preserves the title before commit', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Report');
  sheet.getCell('C4').value = 'Title';
  sheet.getCell('C4').font = { bold: true };
  sheet.mergeCells('C4:D5');
  sheet.spliceRows(1, 2, ['new']);
  sheet.getRow(1).commit();
  assert.throws(() => sheet.spliceRows(2, 1), /commit/);
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.getCell('A1').value, 'new');
  assert.equal(copy.getCell('D4').master.address, 'C3');
  assert.equal(copy.getCell('D4').value, 'Title');
  assert.equal(copy.getCell('C3').font.bold, true);
});

test('streaming column splices move a complete merge before the first commit', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Report');
  sheet.getCell('C4').value = 'Title';
  sheet.getCell('C4').font = { bold: true };
  sheet.getCell('C4').note = 'kept';
  sheet.getCell('C4').name = 'Heading';
  sheet.mergeCells('C4:D5');
  sheet.spliceColumns(1, 0, ['new']);
  sheet.getRow(1).commit();
  assert.throws(() => sheet.spliceColumns(1, 1), /commit/);
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.getCell('A1').value, 'new');
  assert.equal(copy.getCell('E5').master.address, 'D4');
  assert.equal(copy.getCell('E5').value, 'Title');
  assert.equal(copy.getCell('D4').font.bold, true);
  assert.equal(copy.getCell('D4').note, 'kept');
  assert.deepEqual(copy.getCell('D4').names, ['Heading']);
});

test('the streaming writer snapshots reused heights on inserted and displaced rows', async () => {
  const writer = Writer({});
  const sheet = writer.addWorksheet('Heights');
  sheet.addRow(['old']).height = 24;
  const added = sheet.insertRow(1, ['new']);
  assert.equal(added.height, 24);
  added.commit();
  sheet.getRow(2).height = 30;
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.getRow(1).height, 24);
  assert.equal(copy.getRow(2).height, 30);
});

test('column values distinguish a clear from a hole before and after a row commit', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Data');
  const col = sheet.getColumn(2);
  col.values = ['first', 'old', 'keep', 'last'];
  sheet.getCell('B2').font = { bold: true };
  sheet.getRow(1).commit();
  assert.throws(() => {
    col.values = [undefined, 'bad'];
  }, /commit/i);
  assert.equal(sheet.getCell('B2').value, 'old');
  const sparse = [];
  sparse[2] = undefined;
  sparse[4] = 'changed';
  col.values = sparse;
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.getCell('B1').value, 'first');
  assert.equal(copy.getCell('B2').value, null);
  assert.equal(copy.getCell('B2').font.bold, true);
  assert.equal(copy.getCell('B3').value, 'keep');
  assert.equal(copy.getCell('B4').value, 'changed');
});

test('late multi-line headers cannot replace committed text, keys or column definitions', async () => {
  const writer = Writer({});
  const sheet = writer.addWorksheet('Labels');
  const lines = ['First', 'Second'];
  sheet.columns = [{ key: 'label', header: lines, width: 21 }];
  const column = sheet.getColumn('label');
  sheet.getRow(1).commit();
  lines[0] = 'Metadata';
  assert.throws(() => {
    column.header = ['new', 'new'];
  }, /commit/);
  assert.throws(() => {
    column.defn = { key: 'changed', header: ['new', 'new'] };
  }, /commit/);
  assert.throws(() => {
    sheet.columns = [{ key: 'new', header: ['new'] }];
  }, /commit/);
  assert.equal(sheet.getColumnKey('label'), column);
  assert.equal(column.width, 21);
  assert.equal(column.header, lines);
  assert.equal(sheet.getCell('A2').value, 'Second');
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.getCell('A1').value, 'First');
  assert.equal(copy.getCell('A2').value, 'Second');
});

test('a callback fill cannot flush provisional results and permits commit after rollback', async () => {
  const writer = Writer({});
  const sheet = writer.addWorksheet('Results');
  sheet.getCell('B1').value = 'initial';
  assert.throws(
    () =>
      sheet.fillFormula('B1:B3', 'A1+1', (r) => {
        if (r === 2) sheet.getRow(1).commit();
        return r;
      }),
    /commit/i,
  );
  assert.equal(sheet.getCell('B1').value, 'initial');
  assert.equal(sheet.findRow(2), undefined);
  sheet.fillFormula('B1:B3', 'A1+1', (r) => (r === 1 ? 1 : sheet.getCell(r - 1, 2).result + 1));
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.getCell('B3').result, 3);
});

test('a streaming row splice shifts its merged title before the first commit', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Titles');
  sheet.getCell('D3').value = 'Heading';
  sheet.getCell('D3').font = { bold: true };
  sheet.mergeCells('D3:F3');
  sheet.getCell('G3').value = 'last';
  sheet.getRow(3).splice(1, 1);
  sheet.getRow(1).commit();
  assert.throws(() => sheet.getRow(3).splice(1, 1), /commit/);
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.equal(copy.getCell('E3').master.address, 'C3');
  assert.equal(copy.getCell('C3').font.bold, true);
  assert.equal(copy.getCell('E3').value, 'Heading');
  assert.equal(copy.getCell('F3').value, 'last');
});

test('streaming merges write ordered local bounds for reversed endpoints', async () => {
  const writer = Writer({});
  const sheet = writer.addWorksheet('Data');
  sheet.mergeCells([5, 3, 3, 1]);
  sheet.getCell('C5').value = 'Title';
  sheet.getRow(3).commit();
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.deepEqual(copy.model.merges, ['A3:C5']);
  assert.equal(copy.getCell('A3').value, 'Title');
  assert.equal(copy.getCell('C5').master.address, 'A3');
});

test('streaming rejects oversized search formulas on assignment and aborts on invalid late edits', async () => {
  const writer = Writer({ useStyles: true });
  const sheet = writer.addWorksheet('Search');
  const rule = { type: 'containsText', text: 'x'.repeat(8192) };
  const group = { ref: 'B2:B10', rules: [rule] };
  assert.throws(() => sheet.addConditionalFormatting(group), /conditional formula/);
  assert.equal(sheet.conditionalFormatting.length, 0);
  rule.text = 'ready';
  sheet.addConditionalFormatting(group);
  sheet.addRow(['saved']).commit();
  rule.text = 'x'.repeat(8192);
  assert.throws(() => sheet.commit(), /conditional formula/);
  assert.equal(sheet.committed, false);
  assert.equal(rule.priority, undefined);
  await assert.rejects(writer.commit(), /conditional formula/);
});

test('invalid worksheet removal leaves a streaming sheet and its committed notes intact', async () => {
  const writer = Writer({});
  try {
    const sheet = writer.addWorksheet('Keep');
    sheet.getCell('A1').value = 'first';
    sheet.getCell('A1').note = 'note';
    sheet.getRow(1).commit();
    writer.removeWorksheet(null);
    assert.equal(writer.getWorksheet(), sheet);
    assert.equal(writer.commentRefs.length, 1);
    sheet.addRow(['second']);
    await writer.commit();
    const loaded = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet('Keep');
    assert.equal(loaded.getCell('A1').value, 'first');
    assert.equal(loaded.getCell('A1').note, 'note');
    assert.equal(loaded.getCell('A2').value, 'second');
  } finally {
    writer.abort();
  }
});

test('assigning a document model cannot replace streaming worksheets or their committed rows', async () => {
  for (const stage of ['setup', 'pending', 'row', 'sheet']) {
    const writer = Writer({ useSharedStrings: true, useStyles: true, creator: 'Original' });
    const source = new Workbook();
    source.creator = 'Other';
    source.properties.date1904 = true;
    source.addWorksheet('Replacement').addRow(['discard']);
    const input = source.model;
    const active = () => writer.addWorksheet('Original');
    let sheet;
    try {
      if (stage !== 'setup') {
        sheet = active();
        const first = sheet.addRow(['keep']);
        if (stage !== 'pending') first.commit();
        if (stage === 'sheet') sheet.commit();
      }
      writer.model = input;
      input.worksheets[0].name = 'Changed';
      assert.equal(writer.model.worksheets[0].name, 'Replacement');
      assert.equal(writer.creator, 'Original');
      assert.equal(writer.properties.date1904, false);
      assert.equal(writer.getWorksheet('Replacement'), undefined);
      if (stage === 'setup') {
        sheet = active();
        sheet.addRow(['keep']);
      }
      assert.equal(writer.getWorksheet(1), sheet);
      if (stage !== 'sheet') sheet.addRow(['next']).commit();
      await writer.commit();
      const copy = await new Workbook().xlsx.load(writer.stream.read());
      assert.deepEqual(
        copy.worksheets.map((s) => s.name),
        ['Original'],
      );
      assert.equal(copy.creator, 'Original');
      assert.equal(copy.properties.date1904, false);
      assert.equal(copy.getWorksheet().getCell('A1').value, 'keep');
      assert.equal(copy.getWorksheet().getCell('A2').value, stage === 'sheet' ? null : 'next');
    } finally {
      writer.abort();
    }
  }
});

test('empty or invalid model writes cannot detach live rows or erase an earlier assignment', async () => {
  const writer = Writer();
  const sheet = writer.addWorksheet('Live');
  const row = sheet.addRow([123]);
  const source = new Workbook();
  source.title = 'Detached';
  writer.model = source.model;
  assert.equal(writer.getWorksheet(1), sheet);
  assert.equal(writer.model.title, 'Detached');
  assert.throws(() => {
    writer.model = { worksheets: [], properties: { date1904: 1 } };
  }, /properties/);
  assert.equal(writer.model.title, 'Detached');
  assert.equal(writer.getWorksheet(1), sheet);
  row.commit();
  await writer.commit();
  const loaded = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(loaded.getWorksheet('Live').getCell('A1').value, 123);
  assert.notEqual(loaded.title, 'Detached');
  source.title = 'Late';
  writer.model = source.model;
  const detached = writer.model;
  detached.title = 'Edited';
  assert.equal(writer.model.title, 'Late');
  assert.equal(writer.getWorksheet(1), sheet);
  assert.notEqual(writer.title, 'Late');
});

test('writer model assignment snapshots live worksheet inputs apart from pending rows', async () => {
  const writer = Writer();
  const source = new Workbook();
  const tab = source.addWorksheet('Template');
  tab.getCell('B2').value = 12;
  const pending = writer.addWorksheet('Output');
  pending.addRow(['keep']);
  try {
    writer.model = { worksheets: source.worksheets, themes: [] };
    tab.getCell('B2').value = 54;
    assert.equal(writer.model.worksheets[0].rows[0].cells[0].value, 12);
    assert.throws(() => {
      writer.model = { worksheets: source.worksheets, themes: ['invalid'] };
    });
    assert.equal(writer.model.worksheets[0].rows[0].cells[0].value, 12);
    assert.equal(writer.getWorksheet(1), pending);
    await writer.commit();
    const output = await new Workbook().xlsx.load(writer.stream.read());
    assert.equal(output.getWorksheet('Output').getCell('A1').value, 'keep');
    assert.equal(output.getWorksheet('Template'), undefined);
  } finally {
    writer.abort();
  }
});

test('assigned stream worksheet lists cannot redirect registry operations, titles or commits', async () => {
  const writer = Writer();
  const foreign = new Workbook();
  const other = foreign.addWorksheet('Foreign');
  const saved = writer.addWorksheet('Saved');
  const list = [other];
  try {
    assert.deepEqual(writer.worksheets, [saved]);
    writer.worksheets = list;
    assert.equal(writer.worksheets, list);
    assert.equal(writer.getWorksheet(1), saved);
    const second = writer.addWorksheet('Foreign');
    assert.throws(() => {
      second.name = 'saved';
    }, /already exists/);
    const visits = [];
    writer.eachSheet((tab) => visits.push(tab.name));
    assert.deepEqual(visits, ['Saved', 'Foreign']);
    assert.deepEqual(
      writer.model.sheets.map((s) => s.name),
      visits,
    );
    other.name = 'Changed';
    list.push(foreign.addWorksheet('Injected'));
    assert.equal(writer.worksheets[1].name, 'Injected');
    other.addTable({ name: 'Rows', ref: 'A1', columns: [{ name: 'A' }], rows: [[3]] });
    saved.addTable({ name: 'Rows', ref: 'A1', columns: [{ name: 'A' }], rows: [[17]] });
    second.getCell('A1').value = 'Original';
    await writer.commit();
    assert.equal(writer.worksheets, list);
    const bytes = writer.stream.read();
    const parts = unzipSync(bytes);
    const titles = strFromU8(parts['docProps/app.xml']);
    assert.match(titles, />Saved</);
    assert.match(titles, />Foreign</);
    assert.doesNotMatch(titles, />Changed<|>Injected</);
    const copy = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(
      copy.worksheets.map((s) => s.name),
      visits,
    );
    assert.equal(copy.getWorksheet(1).getCell('A2').value, 17);
    assert.equal(copy.getWorksheet(2).getCell('A1').value, 'Original');
    assert.equal(other.getCell('A2').value, 3);
  } finally {
    writer.abort();
  }
});

test('unset and numeric writer options are accepted', async () => {
  for (const options of [
    { useStyles: null, useSharedStrings: null, zip: null, creator: null, created: null },
    { useStyles: 1, useSharedStrings: 1, lastModifiedBy: 0, lastPrinted: null, modified: null },
    { creator: 2024 },
  ]) {
    const sink = new PassThrough();
    const chunks = [];
    sink.on('data', (chunk) => chunks.push(chunk));
    const book = new ExcelTS.stream.xlsx.WorkbookWriter({ stream: sink, ...options });
    const sheet = book.addWorksheet('S', null);
    book.addWorksheet('T', { properties: null, views: null, state: null });
    sheet.getCell('A1').value = 'text';
    sheet.getCell('A1').font = { bold: true };
    await book.commit();
    const loaded = await new Workbook().xlsx.load(Buffer.concat(chunks));
    assert.equal(
      loaded.worksheets[0].getCell('A1').font?.bold,
      options.useStyles ? true : undefined,
    );
    assert.equal(loaded.creator, String(options.creator || 'ExcelJS'));
    assert.equal(loaded.lastModifiedBy, 'ExcelJS');
  }
  assert.throws(() => new ExcelTS.stream.xlsx.WorkbookWriter({ useStyles: 'yes' }), TypeError);
});

test('an empty or null sheet name takes the default name', async () => {
  const writer = Writer();
  assert.deepEqual(
    [writer.addWorksheet(''), writer.addWorksheet(null), writer.addWorksheet()].map((s) => s.name),
    ['sheet1', 'sheet2', 'sheet3'],
  );
  assert.throws(() => writer.addWorksheet('a/b'), RangeError);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.worksheets.length, 3);
});

test('commit resolves to the writer', async () => {
  const writer = Writer();
  writer.addWorksheet('Data').addRow([1]);
  const bytes = await writer.commit().then((done) => {
    assert.equal(done, writer);
    return done.stream.read();
  });
  assert.equal(await writer.commit(), writer);
  assert.equal((await new Workbook().xlsx.load(bytes)).worksheets[0].getCell('A1').value, 1);
});

test('per-sheet string storage takes 0, 1 and null', async () => {
  const writer = Writer({ useSharedStrings: true });
  const modes = [
    [1, 's'],
    [0, 'inlineStr'],
    [null, 'inlineStr'],
    [undefined, 's'],
  ];
  for (const [useSharedStrings] of modes)
    writer.addWorksheet('', { useSharedStrings }).addRow(['text']);
  await writer.commit();
  const files = unzipSync(writer.stream.read());
  for (const [index, [, type]] of modes.entries())
    assert.match(
      strFromU8(files['xl/worksheets/sheet' + (index + 1) + '.xml']),
      new RegExp('<c r="A1" t="' + type + '">'),
    );
});

test('ZIP settings take null, 0, 1 and numeric strings', async () => {
  const plain = {
    comment: '',
    forceLocalTime: false,
    forceZip64: false,
    store: false,
    zlib: { level: 1 },
  };
  for (const [zip, expected] of [
    [{ comment: null, store: null, zlib: null, forceZip64: null, forceLocalTime: null }, {}],
    [{ store: 0, forceZip64: 0, forceLocalTime: 0 }, {}],
    [{ store: 1 }, { store: true }],
    [
      { forceZip64: 1, forceLocalTime: 1 },
      { forceZip64: true, forceLocalTime: true },
    ],
    [{ zlib: { level: null, windowBits: null, dictionary: null } }, {}],
    [{ zlib: { level: '9' } }, { zlib: { level: 9 } }],
    [{ zlib: { level: '0' } }, { store: true, zlib: { level: 0 } }],
    [{ zlib: { level: '3', windowBits: '13' } }, { zlib: { level: 3, windowBits: 13 } }],
  ]) {
    const writer = Writer({ zip });
    assert.deepEqual(writer.zipOptions, { ...plain, ...expected });
    writer.addWorksheet('Data').addRow([17]);
    await writer.commit();
    const copy = await new Workbook().xlsx.load(writer.stream.read());
    assert.equal(copy.worksheets[0].getCell('A1').value, 17);
  }
  for (const zip of [
    { store: 'yes' },
    { forceZip64: 2 },
    { forceLocalTime: 'no' },
    { comment: 5 },
    { zlib: 5 },
    { zlib: { level: 'fast' } },
    { zlib: { level: '10' } },
    { zlib: { level: '' } },
    { zlib: { windowBits: '7' } },
    { zlib: { finishFlush: '2' } },
    { zlib: { dictionary: Uint8Array.of(1) } },
  ])
    assert.throws(() => Writer({ zip }), /Invalid|dictionary/);
});

test('errors tell a released row from a committed sheet', async () => {
  const released = { message: 'Out of bounds: this row has been committed' };
  const writer = Writer();
  const sheet = writer.addWorksheet('Data');
  sheet.columns = [{ header: 'Value', key: 'value' }];
  for (let n = 1; n <= 3; n++) sheet.addRow([n]);
  sheet.getRow(2).commit();
  for (const use of [
    () => sheet.getRow(2),
    () => sheet.getCell('A1'),
    () => sheet.mergeCells('A2:B3'),
    () => (sheet.getColumn(1).header = 'Late'),
  ])
    assert.throws(use, released);
  assert.equal(sheet.getRow(3).number, 3);
  sheet.commit();
  assert.throws(() => sheet.getRow(2), released);
  for (const use of [() => sheet.getRow(9), () => sheet.addRow([9])])
    assert.throws(use, { message: 'Worksheet already committed' });
  // A stopped export still gives its reason.
  const reason = new Error('client left');
  const open = writer.addWorksheet('Open');
  open.addRow([1]).commit();
  writer.abort(reason);
  for (const use of [() => open.addRow([2]), () => open.getRow(1), () => sheet.addRow([9])])
    assert.throws(use, reason);
  await assert.rejects(writer.commit(), reason);
});

test('an import into a streaming writer fails before it reads and leaves the report intact', async () => {
  const writer = Writer();
  writer.addWorksheet('Data').addRow([1]).commit();
  let opened = false;
  const source = {
    [Symbol.asyncIterator]() {
      opened = true;
      return [][Symbol.iterator]();
    },
  };
  for (const run of [
    () => writer.csv.read(source, { sheetName: 'Import' }),
    () => writer.csv.readFile('missing.csv'),
  ])
    await assert.rejects(run(), {
      message: 'A streaming workbook cannot import CSV. Add its rows to a worksheet instead',
    });
  const document = new Workbook();
  document.addWorksheet('Import');
  const bytes = await document.xlsx.writeBuffer();
  for (const run of [
    () => writer.xlsx.load(bytes),
    () => writer.xlsx.read(source),
    () => writer.xlsx.readFile('missing.xlsx'),
  ])
    await assert.rejects(run(), {
      message: 'A streaming workbook cannot load a document. Load it into a Workbook instead',
    });
  assert.equal(opened, false);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.deepEqual(
    copy.worksheets.map((sheet) => sheet.name),
    ['Data'],
  );
});
