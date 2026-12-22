import assert from 'node:assert/strict';
import test from 'node:test';
import { Writable } from 'node:stream';
import { unzipSync } from 'fflate';
import { Workbook, stream } from 'excelts';

function fixture(options) {
  const writer = new stream.xlsx.WorkbookWriter(options);
  const sheet = writer.addWorksheet('Report');
  return { writer, sheet, source: sheet.stream };
}

function collect() {
  const chunks = [];
  const sink = new Writable({
    write(chunk, _encoding, done) {
      assert.ok(Buffer.isBuffer(chunk));
      chunks.push(chunk);
      done();
    },
  });
  return { sink, chunks, bytes: () => Buffer.concat(chunks) };
}

function rows(sheet, count = 155) {
  for (let i = 0; i < count; i++) sheet.addRow([i, 'x'.repeat(1024)]).commit();
}
function xml(bytes, id = 1) {
  return Buffer.from(unzipSync(bytes)['xl/worksheets/sheet' + id + '.xml']);
}
function detached(sink) {
  for (const event of ['error', 'drain', 'close', 'finish'])
    assert.equal(sink.listenerCount(event), 0, event);
}

test('worksheet pipes see the finalized part once and cannot mutate ZIP or other copies', async () => {
  for (const zip of [{ store: true }, { level: 6 }, { zlib: { level: 3 } }]) {
    const { writer, sheet, source } = fixture({ zip });
    const target = collect();
    const corrupt = new Writable({
      write(chunk, _enc, done) {
        chunk.fill(0);
        done();
      },
    });
    assert.equal(source.pipe(corrupt), undefined);
    source.pipe(target.sink);
    source.pipe(target.sink);
    source.cork();
    rows(sheet);
    source.read(12);
    source.uncork();
    const last = sheet.addRow([{ text: 'link', hyperlink: 'https://example.com' }]);
    last.getCell(2).note = 'note';
    last.commit();
    await source.write('<row r="157"><c r="A157"><v>0042</v></c></row>');
    sheet.commit();
    assert.throws(() => source.pipe(collect().sink), /closed/);
    await writer.commit();
    assert.ok(target.sink.writableFinished);
    detached(target.sink);
    const bytes = writer.stream.read();
    const part = xml(bytes);
    assert.deepEqual(target.bytes(), part);
    assert.ok(target.chunks.length >= 3);
    assert.ok(target.chunks.slice(0, -1).every((c) => c.length === 65536));
    assert.match(part.toString(), /<dimension ref="A1:B157"/);
    assert.match(part.toString(), /<hyperlink /);
    assert.match(part.toString(), /<legacyDrawing /);
    assert.doesNotMatch(part.toString(), /0042<\/v>/);
    const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.equal(loaded.getCell('A157').value, 42);
  }
});

test('late attachments start at the active observed block and detach by identity', async () => {
  const { writer, sheet, source } = fixture();
  const gone = collect(),
    late = collect(),
    retained = collect();
  source.pipe(gone.sink);
  source.unpipe(gone.sink);
  rows(sheet, 80);
  source.pipe(late.sink);
  source.cork();
  rows(sheet, 100);
  source.pipe(retained.sink);
  source.unpipe();
  await writer.commit();
  const part = xml(writer.stream.read());
  assert.deepEqual(late.bytes(), part.subarray(65536));
  assert.deepEqual(retained.bytes(), late.bytes());
  assert.equal(gone.sink.writableEnded, false);
  assert.equal(gone.bytes().length, 0);
  detached(gone.sink);
  gone.sink.end();
});

test(
  'unpipe releases a blocked drain and leaves the workbook and sibling intact',
  { timeout: 10000 },
  async () => {
    const { writer, sheet, source } = fixture();
    const waiting = Promise.withResolvers();
    const stalled = new Writable({
      highWaterMark: 1,
      write() {
        waiting.resolve();
      },
    });
    const target = collect();
    source.pipe(stalled);
    source.pipe(target.sink);
    rows(sheet);
    const done = writer.commit();
    await waiting.promise;
    assert.equal(stalled.listenerCount('drain'), 1);
    assert.equal(source.unpipe(stalled), undefined);
    await done;
    assert.equal(stalled.writableEnded, false);
    detached(stalled);
    stalled.destroy();
    assert.deepEqual(target.bytes(), xml(writer.stream.read()));
  },
);

test(
  'worksheet sink failure or cancellation releases blocked output and stops commit',
  { timeout: 10000 },
  async () => {
    for (const mode of ['error', 'abort', 'early']) {
      const { writer, sheet, source } = fixture();
      const error = new Error('sink unavailable');
      const waiting = Promise.withResolvers();
      const target = new Writable({
        highWaterMark: 1,
        write(_chunk, _encoding, done) {
          waiting.resolve();
          if (mode === 'error') done(error);
        },
      });
      source.pipe(target);
      rows(sheet);
      if (mode === 'early') target.emit('error', error);
      const done = writer.commit();
      if (mode === 'abort') {
        await waiting.promise;
        writer.abort(error);
      }
      await assert.rejects(done, (e) => e === error);
      assert.equal(target.destroyed, true);
      assert.equal(writer.stream.destroyed, true);
    }
  },
);

test('removal detaches a committed sheet and malformed input never reaches a sink', async () => {
  for (const mode of ['remove', 'malformed']) {
    const { writer, sheet, source } = fixture();
    const target = collect();
    source.pipe(target.sink);
    rows(sheet);
    if (mode === 'remove') {
      sheet.commit();
      writer.removeWorksheet(sheet.id);
      detached(target.sink);
      writer.addWorksheet('Replacement').addRow(['kept']).commit();
      await writer.commit();
      assert.equal(target.sink.writableEnded, false);
      target.sink.end();
    } else {
      await assert.rejects(source.write('<row r="156"></bad>'));
      await assert.rejects(writer.commit());
      assert.ok(target.sink.destroyed);
    }
    assert.equal(target.bytes().length, 0);
  }
});

test('worksheet pipes reject invalid targets and detect premature closure', async () => {
  const { writer, sheet, source } = fixture();
  for (const sink of [null, {}, source, writer.stream])
    assert.throws(() => source.pipe(sink), TypeError);
  const target = collect().sink;
  target.destroy();
  await new Promise((resolve) => target.once('close', resolve));
  source.pipe(target);
  sheet.addRow([1]).commit();
  await assert.rejects(writer.commit(), /closed/);
});

test('pipes after an explicit flush start at the next generated row or column section', async () => {
  for (const flush of ['uncork', 'read', 'sized']) {
    const { writer, sheet, source } = fixture();
    const columns = collect(),
      after = collect();
    source.uncork();
    source.pipe(columns.sink);
    sheet.getColumn(1).width = 31;
    sheet.addRow(['early']).commit();
    await source.write('<row r="2"><c r="A2"><v>00042</v></c></row>');
    if (flush === 'uncork') source.uncork();
    else source.read(flush === 'sized' ? 100000 : undefined);
    sheet.addRow(['later']).commit();
    source.pipe(after.sink);
    await writer.commit();
    const part = xml(writer.stream.read());
    assert.deepEqual(columns.bytes(), part.subarray(part.indexOf('<cols>')));
    assert.deepEqual(after.bytes(), part.subarray(part.indexOf('<row r="3"')));
  }
});

test(
  'interleaved sheet copies respect slow native compression destinations and final callbacks',
  { timeout: 10000 },
  async () => {
    const { writer, sheet, source } = fixture({ zip: { zlib: { level: 1 } } });
    const other = writer.addWorksheet('Details');
    const second = collect();
    other.stream.pipe(second.sink);
    const chunks = [];
    const waiting = Promise.withResolvers();
    const slow = new Writable({
      highWaterMark: 1,
      write(chunk, _enc, done) {
        chunks.push(chunk);
        setImmediate(done);
      },
      final(done) {
        waiting.resolve(done);
      },
    });
    source.pipe(slow);
    for (let i = 1; i <= 155; i++) {
      sheet.addRow([i, 'x'.repeat(1024)]).commit();
      other.addRow(['detail', i]).commit();
    }
    await writer.addStyles();
    assert.equal(chunks.length, 0);
    const commit = writer.commit();
    const release = await waiting.promise;
    assert.equal(slow.writableFinished, false);
    assert.equal(second.chunks.length, 0);
    release();
    await commit;
    const bytes = writer.stream.read();
    assert.deepEqual(Buffer.concat(chunks), xml(bytes));
    assert.deepEqual(second.bytes(), xml(bytes, 2));
    assert.equal(slow.writableFinished, true);
    detached(slow);
    detached(second.sink);
  },
);

test('unpipe from inside a write suppresses a later destination and releases its listeners', async () => {
  const { writer, sheet, source } = fixture();
  const before = collect(),
    removed = collect();
  const first = new Writable({
    write(_chunk, _encoding, done) {
      source.unpipe(removed.sink);
      done();
    },
  });
  source.pipe(first);
  source.pipe(removed.sink);
  source.pipe(before.sink);
  rows(sheet);
  await writer.commit();
  assert.equal(removed.sink.writableEnded, false);
  assert.equal(removed.bytes().length, 0);
  detached(removed.sink);
  removed.sink.end();
  assert.deepEqual(before.bytes(), xml(writer.stream.read()));
});
