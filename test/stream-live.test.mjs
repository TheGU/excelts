// The writer sends ZIP parts while the caller is still producing rows.
import assert from 'node:assert/strict';
import { EventEmitter, once } from 'node:events';
import { mkdtempSync, readdirSync, rmSync, statSync } from 'node:fs';
import { createServer, get } from 'node:http';
import * as http2 from 'node:http2';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { PassThrough, Writable } from 'node:stream';
import { pipeline } from 'node:stream/promises';
import test from 'node:test';
import { setImmediate as turn } from 'node:timers/promises';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';
import { randomBytes } from 'node:crypto';

const created = new Date('2024-01-01T00:00:00Z');
const png = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
  'base64',
);
const Writer = (options) => new stream.xlsx.WorkbookWriter({ created, ...options });

function collect(options) {
  const chunks = [];
  const sink = new Writable({
    write(chunk, _encoding, done) {
      chunks.push(Buffer.from(chunk));
      done();
    },
    ...options,
  });
  return {
    sink,
    get size() {
      return chunks.reduce((total, chunk) => total + chunk.length, 0);
    },
    bytes: () => Buffer.concat(chunks),
    text: () => Buffer.concat(chunks).toString('latin1'),
  };
}

// Several event loop turns let the writer catch up without depending on a clock.
async function settle(turns = 50) {
  for (let i = 0; i < turns; i++) await turn();
}

// Native compression finishes on another thread.
async function until(condition) {
  while (!condition()) await turn();
}

function fill(sheet, from, to, label = 'row') {
  for (let n = from; n <= to; n++) sheet.addRow([n, label + n + ' ' + 'x'.repeat(1000)]).commit();
}

// Compressors can hold back repetitive rows for a long time.
function fillNoise(sheet, from, to) {
  for (let n = from; n <= to; n++) sheet.addRow([n, randomBytes(750).toString('base64')]).commit();
}

const parts = (bytes) =>
  Object.fromEntries(
    Object.entries(unzipSync(bytes)).map(([name, part]) => [name, strFromU8(part)]),
  );

// Give each test its own spool directory and require that it ends empty.
async function withSpools(run) {
  const base = mkdtempSync(join(tmpdir(), 'live-spools-'));
  const previous = process.env.TMPDIR;
  process.env.TMPDIR = base;
  try {
    await run({
      files: () => readdirSync(base),
      size: () =>
        readdirSync(base).reduce(
          (total, dir) => total + statSync(join(base, dir, 'spool')).size,
          0,
        ),
    });
    assert.deepEqual(readdirSync(base), []);
  } finally {
    if (previous === undefined) delete process.env.TMPDIR;
    else process.env.TMPDIR = previous;
    rmSync(base, { recursive: true, force: true });
  }
}

test(
  'rows reach the destination before the sheet and the workbook commit',
  { timeout: 60000 },
  async () => {
    for (const zip of [undefined, { store: true }, { zlib: { strategy: 1, chunkSize: 4096 } }]) {
      const target = collect();
      const writer = Writer({ stream: target.sink, zip });
      assert.equal(target.size, 0);
      await until(() => target.size > 0);
      assert.equal(target.bytes().readUInt32LE(0), 0x04034b50);
      const sheet = writer.addWorksheet('Live');
      for (let block = 0; block < 4; block++) {
        fillNoise(sheet, block * 300 + 1, block * 300 + 300);
        const previous = target.size;
        await until(() => target.size > previous);
      }
      let entries = 0;
      writer.zip.on('entry', () => entries++);
      sheet.commit();
      await until(() => entries === 1);
      const last = writer.addWorksheet('Last');
      last.addRow(['tail']).commit();
      last.commit();
      await until(() => entries === 2);
      const before = target.size;
      await writer.commit();
      assert.ok(before > target.size - 20000, `${before} of ${target.size} bytes`);
      const copy = await new Workbook().xlsx.load(target.bytes());
      assert.equal(copy.getWorksheet('Live').getCell('A1200').value, 1200);
      assert.equal(copy.getWorksheet('Last').getCell('A1').value, 'tail');
    }
  },
);

test('interleaved sheets are written in creation order and a later sheet waits in its spool', async () => {
  await withSpools(async (spools) => {
    const target = collect();
    const writer = Writer({ stream: target.sink, zip: { store: true } });
    const entries = [];
    writer.zip.on('entry', ({ name, sourceType }) => entries.push([name, sourceType]));
    const first = writer.addWorksheet('First');
    const second = writer.addWorksheet('Second');
    for (let block = 0; block < 3; block++) {
      fill(second, block * 200 + 1, block * 200 + 200, 'second');
      fill(first, block * 200 + 1, block * 200 + 200, 'first');
      await settle();
    }
    assert.match(target.text(), /first400 /);
    assert.doesNotMatch(target.text(), /second1 /);
    assert.deepEqual(entries, [['_rels/.rels', 'buffer']]);
    // A finished later sheet cannot overtake the open one.
    second.commit();
    await settle();
    assert.doesNotMatch(target.text(), /second1 /);
    assert.equal(spools.files().length, 2);
    first.commit();
    await settle();
    assert.match(target.text(), /second600 /);
    assert.deepEqual(entries.slice(1), [
      ['xl/worksheets/sheet1.xml', 'stream'],
      ['xl/worksheets/sheet2.xml', 'stream'],
    ]);
    assert.deepEqual(spools.files(), []);
    await writer.commit();
    assert.deepEqual(Object.keys(unzipSync(target.bytes())).slice(0, 3), [
      '_rels/.rels',
      'xl/worksheets/sheet1.xml',
      'xl/worksheets/sheet2.xml',
    ]);
  });
});

test('a blocked destination leaves rows on disk and the file shrinks when it drains', async () => {
  await withSpools(async (spools) => {
    const chunks = [];
    const waiting = [];
    let blocked = true;
    const sink = new Writable({
      highWaterMark: 1,
      write(chunk, _encoding, done) {
        chunks.push(Buffer.from(chunk));
        if (blocked) waiting.push(done);
        else done();
      },
    });
    const release = () => {
      blocked = false;
      for (const done of waiting.splice(0)) done();
    };
    const writer = Writer({ stream: sink, zip: { store: true } });
    const sheet = writer.addWorksheet('Slow');
    for (let block = 0; block < 10; block++) {
      fill(sheet, block * 400 + 1, block * 400 + 400);
      await settle(5);
    }
    // Only one unfinished block may stay in memory behind the stalled write.
    assert.ok(spools.size() > 4000 * 1000 - 65536, `${spools.size()} spooled bytes`);
    assert.ok(Buffer.concat(chunks).length < 1000);
    release();
    await settle(400);
    assert.equal(spools.size(), 0);
    assert.ok(Buffer.concat(chunks).length > 4000 * 1000 - 65536);
    // Later rows reuse the same file from the start.
    blocked = true;
    fill(sheet, 4001, 4400);
    await settle(5);
    fill(sheet, 4401, 4800);
    assert.ok(spools.size() > 0 && spools.size() < 1000 * 1000);
    release();
    await writer.commit();
    const copy = await new Workbook().xlsx.load(Buffer.concat(chunks));
    const loaded = copy.getWorksheet('Slow');
    for (const n of [1, 65, 66, 2000, 4000, 4001, 4400, 4401, 4800])
      assert.match(loaded.getCell(n, 2).value, new RegExp('^row' + n + ' x{1000}$'));
  });
});

test('a producer that keeps up with its destination needs no temporary file', async () => {
  await withSpools(async (spools) => {
    const target = collect();
    const writer = Writer({ stream: target.sink });
    const sheet = writer.addWorksheet('Paced');
    for (let n = 1; n <= 500; n++) {
      fill(sheet, n, n);
      if (n % 20 === 0) await settle(3);
      assert.deepEqual(spools.files(), []);
    }
    await writer.commit();
    const copy = await new Workbook().xlsx.load(target.bytes());
    assert.equal(copy.getWorksheet('Paced').rowCount, 500);
  });
});

test('failures while rows are live stop the next commit and remove the spools', async () => {
  const reason = new Error('client went away');
  const unhandled = [];
  const note = (error) => unhandled.push(error);
  process.on('unhandledRejection', note);
  try {
    for (const mode of ['error', 'close', 'abort', 'signal', 'dispose']) {
      for (const zip of [undefined, { zlib: { strategy: 1 } }]) {
        await withSpools(async (spools) => {
          const controller = new AbortController();
          let fail;
          const target = collect({
            write(_chunk, _encoding, done) {
              done(fail);
            },
          });
          const writer = Writer({ stream: target.sink, signal: controller.signal, zip });
          const errors = [];
          writer.zip.on('error', (error) => errors.push(error));
          const live = writer.addWorksheet('Live');
          const later = writer.addWorksheet('Later');
          fillNoise(live, 1, 300);
          fillNoise(later, 1, 300);
          await settle();
          await until(() => writer.zip.pointer() > 0);
          assert.equal(spools.files().length, 2);
          if (mode === 'error') fail = reason;
          fillNoise(live, 301, 600);
          const pending = [live, later].map((sheet) => sheet.addRow(['pending']));
          if (mode === 'close') target.sink.destroy();
          if (mode === 'abort') writer.abort(reason);
          if (mode === 'signal') controller.abort(reason);
          if (mode === 'dispose') await writer[Symbol.asyncDispose]();
          // The caller learns about the failure only later.
          await until(() => errors.length);
          await settle();
          assert.deepEqual(spools.files(), []);
          const expected =
            mode === 'close'
              ? /closed before finish/
              : mode === 'dispose'
                ? { name: 'AbortError' }
                : (error) => error === reason;
          for (const row of pending) assert.throws(() => row.commit(), expected);
          assert.throws(() => live.addRow(['late']));
          assert.throws(() => writer.addWorksheet('Late'), expected);
          await assert.rejects(writer.commit(), expected);
          assert.equal(target.sink.destroyed, true);
          assert.equal(errors.length, 1);
        });
      }
    }
    await settle();
    assert.deepEqual(unhandled, []);
  } finally {
    process.off('unhandledRejection', note);
  }
});

test('a file destination that cannot be opened stops the rows', async () => {
  const writer = Writer({ filename: join(tmpdir(), 'missing-folder', 'output.xlsx') });
  const row = writer.addWorksheet('Rows').addRow([1]);
  await new Promise((resolve) => writer.stream.once('close', resolve));
  await settle();
  assert.throws(() => row.commit(), { code: 'ENOENT' });
  await assert.rejects(writer.commit(), { code: 'ENOENT' });
});

// Exercise every part whose identifiers are settled before the workbook ends.
async function report(pause) {
  const target = collect();
  const writer = Writer({ stream: target.sink, useStyles: true, useSharedStrings: true });
  const rule = (color) => ({
    type: 'expression',
    formulae: ['A1>1'],
    style: { font: { color: { argb: color } } },
  });
  const picture = writer.addImage({ buffer: png, extension: 'png' });
  const first = writer.addWorksheet('First', {
    views: [{ state: 'frozen', ySplit: 1 }],
    properties: { tabColor: { argb: 'FF112233' } },
  });
  const second = writer.addWorksheet('Second');
  first.getColumn(1).width = 24;
  first.addBackgroundImage(picture);
  first.addImage(picture, 'F2:G4');
  first.addTable({ name: 'Totals', ref: 'I1', columns: [{ name: 'Item' }], rows: [['kept']] });
  for (let n = 1; n <= 400; n++) {
    const row = first.getRow(n);
    row.getCell(1).value = n;
    row.getCell(2).value = 'text ' + (n % 7) + 'y'.repeat(300);
    if (n % 90 === 0) row.getCell(3).note = 'note ' + n;
    if (n % 80 === 0)
      row.getCell(4).value = { text: 'link ' + n, hyperlink: 'https://example.org/?q=' + n };
    if (n % 50 === 0) row.getCell(1).numFmt = '0.00';
    // Inline text keeps enough bytes in the sheet to fill several blocks.
    row.getCell(5).value = { formula: 'LEN("' + 'z'.repeat(400) + '")', result: 400 };
    row.commit();
    second.addRow([n * 2, new Date(Date.UTC(2024, 0, 1 + (n % 28)))]).commit();
    if (n % 60 === 0) await pause();
  }
  first.mergeCells('A401:C402');
  first.addConditionalFormatting({ ref: 'A1:A9', rules: [rule('FFFF0000')] });
  second.addConditionalFormatting({ ref: 'A1:A9', rules: [rule('FF00FF00'), rule('FFFF0000')] });
  second.getCell('E401').note = 'later note';
  first.autoFilter = 'A1:C1';
  second.commit();
  await pause();
  const protecting = first.protect('secret', { spinCount: 2000, sort: true });
  first.commit();
  await pause();
  writer.addWorksheet('Third').addRow(['end']);
  await pause();
  const early = target.text().includes('xl/worksheets/sheet1.xml');
  await writer.commit();
  await protecting;
  return { bytes: target.bytes(), early };
}

test('the same input gives the same entries and parts with and without pauses', async () => {
  const outputs = [];
  for (const pause of [() => {}, turn, () => settle(30)]) outputs.push(await report(pause));
  assert.deepEqual(
    outputs.map(({ early }) => early),
    [false, true, true],
  );
  const secret = /(saltValue|hashValue)="[^"]+"/g;
  const [expected, ...others] = outputs.map(({ bytes }) =>
    Object.entries(parts(bytes)).map(([name, xml]) => [name, xml.replaceAll(secret, '$1')]),
  );
  for (const actual of others) assert.deepEqual(actual, expected);
});

test('a live first sheet keeps its links, notes, pictures, rules and pending protection', async () => {
  const { bytes } = await report(() => settle(30));
  const files = parts(bytes);
  assert.doesNotMatch(files['xl/worksheets/sheet1.xml'], /<dimension/);
  assert.match(files['xl/worksheets/sheet1.xml'], /hashValue="[^"]{80,}"/);
  const copy = await new Workbook().xlsx.load(bytes);
  const [first, second, third] = copy.worksheets;
  assert.equal(first.getCell('A400').numFmt, '0.00');
  assert.equal(first.getCell('C360').note, 'note 360');
  assert.equal(first.getCell('D400').hyperlink, 'https://example.org/?q=400');
  assert.equal(first.getImages().length, 1);
  assert.equal(first.getBackgroundImageId(), first.getImages()[0].imageId);
  assert.deepEqual(Buffer.from(copy.getImage(0).buffer), png);
  assert.equal(first.getTable('Totals').table.name, 'Totals');
  assert.equal(first.getCell('C402').master.address, 'A401');
  assert.equal(first.sheetProtection.spinCount, 2000);
  assert.equal(first.sheetProtection.sort, true);
  assert.deepEqual(first.conditionalFormattings[0].rules[0].style.font.color, { argb: 'FFFF0000' });
  assert.deepEqual(
    second.conditionalFormattings[0].rules.map((rule) => rule.style.font.color.argb),
    ['FF00FF00', 'FFFF0000'],
  );
  assert.equal(second.getCell('E401').note, 'later note');
  assert.equal(second.sheetProtection ?? null, null);
  assert.equal(third.getCell('A1').value, 'end');
});

async function serve(t, respond) {
  const server = createServer((_request, response) => void respond(response));
  t.after(() => server.close());
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  const request = get({ port: server.address().port, host: '127.0.0.1', agent: false });
  const [response] = await once(request, 'response');
  return { request, response };
}

for (const [name, open] of [
  ['the destination', (response) => Writer({ stream: response })],
  [
    'a pipe from memory',
    (response) => {
      const writer = Writer();
      writer.stream.pipe(response);
      return writer;
    },
  ],
])
  test(`an HTTP client receives rows while they are produced with ${name}`, async (t) => {
    const more = Promise.withResolvers();
    const { response } = await serve(t, async (output) => {
      const writer = open(output);
      const sheet = writer.addWorksheet('Download');
      fillNoise(sheet, 1, 1000);
      await more.promise;
      fill(sheet, 1001, 1100);
      await writer.commit();
    });
    const chunks = [];
    let size = 0;
    for await (const chunk of response) {
      chunks.push(chunk);
      size += chunk.length;
      // The server cannot finish before the client has seen compressed rows.
      if (size > 5000) more.resolve();
    }
    const copy = await new Workbook().xlsx.load(Buffer.concat(chunks));
    assert.equal(copy.getWorksheet('Download').rowCount, 1100);
  });

test('a client that disconnects during production stops the writer', async (t) => {
  const failed = Promise.withResolvers();
  const { request, response } = await serve(t, async (output) => {
    const writer = Writer({ stream: output });
    const sheet = writer.addWorksheet('Download');
    await assert.rejects(async () => {
      for (let n = 1; ; n += 100) {
        fillNoise(sheet, n, n + 99);
        await turn();
      }
    }, /closed before finish/);
    failed.resolve(writer.commit());
  });
  await once(response, 'data');
  request.destroy();
  await assert.rejects(failed.promise, /closed before finish/);
});

// The handler starts once the client has left, as after a slow query.
async function abandoned(t, server, request) {
  const served = Promise.withResolvers();
  server.on('request', (_request, response) => {
    response.once('close', () => served.resolve(response));
    request.leave();
  });
  t.after(() => server.close());
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  request.start(server.address().port);
  return served.promise;
}

for (const [name, server, request] of [
  [
    'HTTP',
    createServer(),
    {
      start(port) {
        this.message = get({ port, host: '127.0.0.1', agent: false }).on('error', () => {});
      },
      leave() {
        this.message.destroy();
      },
    },
  ],
  [
    'HTTP/2',
    http2.createServer(),
    {
      start(port) {
        this.session = http2.connect('http://127.0.0.1:' + port).on('error', () => {});
        this.session.request({ ':path': '/' }).on('error', () => {});
      },
      leave() {
        this.session.destroy();
      },
    },
  ],
])
  test(`a writer for an ${name} response that is already closed stops at once`, async (t) => {
    const response = await abandoned(t, server, request);
    const writer = Writer({ stream: response });
    fill(writer.addWorksheet('Download'), 1, 100);
    await assert.rejects(writer.commit(), /closed before finish/);
    const book = new Workbook();
    book.addWorksheet('Download');
    await assert.rejects(book.xlsx.write(response), /closed before finish/);
  });

test('aborting a download breaks the connection of the client', async (t) => {
  const aborted = Promise.withResolvers();
  const received = Promise.withResolvers();
  const { response } = await serve(t, async (output) => {
    const writer = Writer({ stream: output });
    fillNoise(writer.addWorksheet('Download'), 1, 1000);
    await received.promise;
    writer.abort(new Error('query failed'));
    await assert.rejects(writer.commit(), /query failed/);
    await once(output, 'close');
    aborted.resolve(output);
  });
  await assert.rejects(
    async () => {
      for await (const chunk of response) if (chunk.length) received.resolve();
    },
    { code: 'ECONNRESET' },
  );
  const output = await aborted.promise;
  assert.equal(output.destroyed, true);
  assert.equal(output.listenerCount('error'), 0);
});

// Streams of other packages share no class with node:stream.
class ForeignSink extends EventEmitter {
  destroyed = false;
  #pending = Promise.withResolvers();
  writing = this.#pending.promise;
  write() {
    this.#pending.resolve();
    return false;
  }
  end() {}
}
class DestroyableSink extends ForeignSink {
  destroy() {
    this.destroyed = true;
  }
}
for (const [name, Sink] of [
  ['with', DestroyableSink],
  ['without', ForeignSink],
])
  test(`a late write error of an aborted sink ${name} destroy() is handled`, async () => {
    const sink = new Sink();
    const writer = Writer({ stream: sink });
    writer.addWorksheet('Rows').addRow([1]).commit();
    const committing = writer.commit();
    await sink.writing;
    writer.abort(new Error('stopped'));
    await assert.rejects(committing, /stopped/);
    assert.equal(sink.destroyed, sink instanceof DestroyableSink);
    // Without a listener this would throw here.
    sink.emit('error', new Error('disk full'));
    sink.emit('close');
    for (const event of ['error', 'close', 'drain', 'finish'])
      assert.equal(sink.listenerCount(event), 0, event);
  });

test('an archive copy cannot start after the first byte', async () => {
  const target = collect();
  const writer = Writer({ stream: target.sink });
  await writer.promise;
  const early = collect();
  const late = new PassThrough();
  writer.zip.pipe(early.sink);
  await settle();
  assert.ok(writer.zip.pointer() > 0);
  assert.throws(() => writer.zip.pipe(late), /already started/);
  assert.equal(late.listenerCount('close'), new PassThrough().listenerCount('close'));
  // Repeating an attached destination stays harmless.
  assert.equal(writer.zip.pipe(early.sink), early.sink);
  assert.equal(writer.zip.pipe(target.sink), target.sink);
  writer.addWorksheet('Rows').addRow(['kept']).commit();
  await writer.commit();
  assert.deepEqual(early.bytes(), target.bytes());
  await new Workbook().xlsx.load(target.bytes());
});

test('a worksheet can be removed until its first bytes are sent', async () => {
  const writer = Writer();
  const waiting = writer.addWorksheet('Waiting');
  waiting.addRow(['short']).commit();
  waiting.getCell('A2').note = 'gone';
  waiting.getRow(2).commit();
  await settle();
  writer.removeWorksheet(waiting.id);
  const live = writer.addWorksheet('Live');
  const later = writer.addWorksheet('Later');
  fill(live, 1, 200);
  live.getCell('B201').note = 'kept';
  live.getRow(201).commit();
  fill(later, 1, 200);
  await settle();
  assert.throws(() => writer.removeWorksheet(live.id), /already started/);
  assert.equal(writer.getWorksheet('Live'), live);
  assert.equal(writer.commentRefs.length, 1);
  live.addRow(['still open']).commit();
  writer.removeWorksheet('Later');
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.deepEqual(
    copy.worksheets.map((sheet) => sheet.name),
    ['Live'],
  );
  assert.equal(copy.getWorksheet('Live').getCell('B201').note, 'kept');
  assert.equal(copy.getWorksheet('Live').getCell('A202').value, 'still open');
});

test('a committed sheet accepts no picture or table changes that its XML cannot name', async () => {
  const writer = Writer();
  const image = writer.addImage({ buffer: png, extension: 'png' });
  const sheet = writer.addWorksheet('Closed');
  sheet.addTable({ name: 'Kept', ref: 'A1', columns: [{ name: 'Item' }], rows: [['one']] });
  sheet.commit();
  assert.throws(() => sheet.addImage(image, 'A1:B2'), /committed/);
  assert.throws(() => sheet.removeTable('Kept'), /committed/);
  assert.throws(
    () => sheet.addTable({ name: 'New', ref: 'D1', columns: [{ name: 'Item' }], rows: [['two']] }),
    /committed/,
  );
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet().getTable('Kept').table.name, 'Kept');
  assert.equal(copy.getWorksheet().getImages().length, 0);
});

test('worksheet observers release blocks to the archive as they leave the window', async () => {
  const target = collect();
  const writer = Writer({ stream: target.sink, zip: { store: true } });
  const sheet = writer.addWorksheet('Observed');
  const { stream: input } = sheet;
  sheet.addRow(['flushed']).commit();
  await settle();
  assert.doesNotMatch(target.text(), /flushed/);
  input.uncork();
  await settle();
  assert.match(target.text(), /flushed/);
  input.cork();
  fill(sheet, 2, 200);
  await settle();
  assert.doesNotMatch(target.text(), /row2 /);
  assert.match(Buffer.from(input.toBuffer()).toString(), /row2 .*row200 /);
  // A copy attached now begins with the first block that is still retained.
  const late = collect();
  input.pipe(late.sink);
  input.uncork();
  await settle();
  assert.match(target.text(), /row200 /);
  assert.match(late.text(), /^<row r="2".*row200 /);
  fill(sheet, 201, 400);
  await settle();
  const rolled = collect();
  input.pipe(rolled.sink);
  await writer.commit();
  const xml = parts(target.bytes())['xl/worksheets/sheet1.xml'];
  assert.equal(late.text(), xml.slice(xml.indexOf('<row r="2"')));
  assert.ok(rolled.size > 0 && rolled.size < 70000 && xml.endsWith(rolled.text()));
});

test('supplemental parts follow the sheets as soon as they are requested', async () => {
  const target = collect();
  const writer = Writer({ stream: target.sink });
  const entries = [];
  const progress = [];
  writer.zip.on('entry', ({ name }) => entries.push(name));
  writer.zip.on('progress', (state) => progress.push(state.entries));
  await settle();
  assert.deepEqual(entries, ['_rels/.rels']);
  writer.addWorksheet('Rows').addRow(['kept']).commit();
  await writer.addStyles();
  await writer.addOfficeRels();
  await writer.addStyles();
  await settle();
  assert.deepEqual(entries, ['_rels/.rels', 'xl/worksheets/sheet1.xml', 'xl/styles.xml']);
  assert.throws(() => writer.addWorksheet('Late'), /finalized/);
  await writer.commit();
  assert.deepEqual(entries, Object.keys(unzipSync(target.bytes())));
  assert.deepEqual(
    progress.map((state) => state.processed),
    entries.map((_, index) => index + 1),
  );
  assert.equal(progress.at(-1).total, entries.length);
});

test('aborting right after construction sends nothing', async () => {
  const target = collect();
  const writer = Writer({ stream: target.sink });
  writer.abort(new Error('unused'));
  await settle();
  assert.equal(target.size, 0);
  await assert.rejects(writer.commit(), /unused/);
});

// Each reader of a memory destination must see the archive while rows are still produced.
const memoryReaders = {
  pipe: (source, sink) => {
    source.pipe(sink);
    return once(sink, 'finish');
  },
  pipeline: (source, sink) => pipeline(source, sink),
  'async iteration': async (source, sink) => {
    for await (const chunk of source) if (!sink.write(chunk)) await once(sink, 'drain');
    sink.end();
  },
};
for (const [name, read] of Object.entries(memoryReaders)) {
  test(`memory output reaches ${name} early and does not pile up`, { timeout: 60000 }, async () => {
    const target = collect();
    const writer = Writer({ zip: { store: true } });
    const reading = read(writer.stream, target.sink);
    const sheet = writer.addWorksheet('Rows');
    let held = 0;
    for (let block = 0; block < 20; block++) {
      fill(sheet, block * 200 + 1, block * 200 + 200);
      await settle(20);
      held = Math.max(held, writer.stream.toBuffer()?.length ?? 0);
      assert.ok(target.size > block * 200 * 1000, `${target.size} bytes after block ${block}`);
    }
    // A producer that never yields leaves its backlog on disk until the commit.
    fill(sheet, 4001, 8000);
    const watch = setInterval(() => {
      held = Math.max(held, writer.stream.toBuffer()?.length ?? 0);
    }, 1);
    await writer.commit();
    clearInterval(watch);
    await reading;
    assert.ok(held < 512 * 1024, `${held} bytes held`);
    assert.match(parts(target.bytes())['xl/worksheets/sheet1.xml'], />row1 .*>row8000 /);
  });

  test(`memory output finishes without waiting for ${name}`, { timeout: 60000 }, async () => {
    const writer = Writer({ zip: { store: true } });
    const pass = new PassThrough();
    const reading = read(writer.stream, pass);
    fill(writer.addWorksheet('Rows'), 1, 500);
    // Callers commonly hand the other end to an upload only after the commit.
    await writer.commit();
    const chunks = [];
    for await (const chunk of pass) chunks.push(chunk);
    await reading;
    const copy = await new Workbook().xlsx.load(Buffer.concat(chunks));
    assert.equal(copy.getWorksheet('Rows').rowCount, 500);
  });

  test(`memory output delivers a finished archive to ${name}`, async () => {
    const target = collect();
    const writer = Writer();
    writer.addWorksheet('Rows').addRow(['late']).commit();
    await writer.commit();
    const expected = writer.stream.toBuffer();
    await read(writer.stream, target.sink);
    assert.deepEqual(target.bytes(), expected);
    assert.equal(writer.stream.toBuffer(), null);
  });
}

test('cancelling the writer fails a pipeline from memory', async () => {
  const target = collect();
  const writer = Writer();
  const reading = pipeline(writer.stream, target.sink);
  const failure = assert.rejects(reading, /closed before finish|Premature close/i);
  fill(writer.addWorksheet('Rows'), 1, 200);
  await settle();
  writer.abort(new Error('stop'));
  await failure;
  assert.equal(target.sink.destroyed, true);
  await assert.rejects(writer.commit(), /stop/);
});

test('a failed pipeline destination cancels the memory writer', async () => {
  const writer = Writer({ zip: { store: true } });
  const sink = new Writable({
    write(_chunk, _encoding, done) {
      done(new Error('disk full'));
    },
  });
  const failure = assert.rejects(pipeline(writer.stream, sink), /disk full/);
  const sheet = writer.addWorksheet('Rows');
  await failure;
  await settle();
  assert.throws(() => sheet.addRow([1]));
  await assert.rejects(writer.commit(), /disk full/);
});

test('memory output has one reader at a time and corking holds its delivery', async () => {
  const target = collect();
  const writer = Writer();
  const { stream: source } = writer;
  source.cork();
  const reading = memoryReaders['async iteration'](source, target.sink);
  await settle();
  assert.equal(target.size, 0);
  assert.ok(source.toBuffer().length > 0);
  assert.throws(() => source.pipe(new PassThrough()), /already has a reader/);
  await assert.rejects(async () => {
    for await (const chunk of source) assert.fail(String(chunk));
  }, /already has a reader/);
  source.uncork();
  await settle();
  assert.ok(target.size > 0);
  // Finishing releases corked bytes too.
  source.cork();
  writer.addWorksheet('Rows').addRow(['kept']).commit();
  await writer.commit();
  await reading;
  const copy = await new Workbook().xlsx.load(target.bytes());
  assert.equal(copy.getWorksheet('Rows').getCell('A1').value, 'kept');
});

test('memory output is free again after its destination drops several sources', async () => {
  const writer = Writer();
  const other = new PassThrough();
  const shared = new PassThrough();
  shared.resume();
  other.pipe(shared, { end: false });
  writer.stream.pipe(shared, { end: false });
  other.unpipe(shared);
  writer.stream.unpipe(shared);
  writer.addWorksheet('Rows').addRow(['kept']).commit();
  await writer.commit();
  const chunks = [];
  for await (const chunk of writer.stream) chunks.push(chunk);
  const copy = await new Workbook().xlsx.load(Buffer.concat(chunks));
  assert.equal(copy.getWorksheet('Rows').getCell('A1').value, 'kept');
});
