import assert from 'node:assert/strict';
import { Writable } from 'node:stream';
import { finished } from 'node:stream/promises';
import test from 'node:test';
import { stream, Workbook } from '@thegu/excelts';

function report(options) {
  const writer = new stream.xlsx.WorkbookWriter(options);
  writer.addWorksheet('Rows').addRow(['Report', 7]).commit();
  return writer;
}

async function check(bytes) {
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet('Rows').getCell('B1').value, 7);
}

test('memory data observers receive detached bytes and can unsubscribe', async () => {
  const writer = report();
  const source = writer.stream;
  const removed = () => assert.fail('removed listener');
  source.on('data', removed);
  source.removeListener('data', removed);
  const seen = [];
  let first;
  source.once('data', (chunk) => {
    first = Buffer.from(chunk);
    assert.equal(source.toBuffer(), null);
  });
  source.on('data', (chunk) => {
    seen.push(Buffer.from(chunk));
    chunk.fill(0);
  });
  await writer.commit();
  assert.deepEqual(first, seen[0]);
  assert.deepEqual(Buffer.concat(seen), source.toBuffer());
  await check(source.read());
});

test('paused output can be drained incrementally by readable observers', async () => {
  const writer = report();
  const source = writer.stream;
  const chunks = [];
  source.pause();
  source.on('data', () => assert.fail('paused'));
  source.on('readable', () => chunks.push(source.read()));
  await writer.commit();
  assert.ok(chunks.length > 1);
  assert.ok(chunks.every((chunk) => chunk.length));
  assert.equal(source.toBuffer(), null);
  source.resume();
  assert.equal(source.isPaused(), false);
  await check(Buffer.concat(chunks));
});

test(
  'a slow memory pipe takes precedence over observers even when paused',
  { timeout: 5000 },
  async () => {
    const writer = report();
    const source = writer.stream;
    const chunks = [];
    const sink = new Writable({
      highWaterMark: 1,
      write(chunk, _encoding, done) {
        chunks.push(chunk);
        setImmediate(done);
      },
    });
    source.on('data', () => assert.fail('piped data'));
    source.on('readable', () => assert.fail('piped readable'));
    source.pipe(sink);
    source.pause();
    await Promise.all([finished(sink), writer.commit()]);
    assert.equal(source.isPaused(), true);
    await check(Buffer.concat(chunks));
  },
);

test(
  'detaching a pipe restores observation and keeps the archive for a late pipe',
  { timeout: 5000 },
  async () => {
    const writer = report();
    const source = writer.stream;
    const seen = [];
    const piped = [];
    const sink = new Writable({
      write(chunk, _encoding, done) {
        piped.push(chunk);
        done();
      },
    });
    source.pipe(sink);
    source.unpipe(sink);
    source.on('data', (chunk) => seen.push(chunk));
    await writer.commit();
    assert.ok(seen.length);
    assert.equal(piped.length, 0);
    source.pipe(sink);
    await finished(sink);
    assert.deepEqual(Buffer.concat(piped), Buffer.concat(seen));
    await check(Buffer.concat(piped));
  },
);

for (const event of ['data', 'readable']) {
  for (const action of ['cancel', 'throw']) {
    test(
      `memory ${event} observer can ${action} without leaking partial output`,
      { timeout: 5000 },
      async () => {
        const writer = report();
        const source = writer.stream;
        const failure = new Error('interrupted output');
        const closed = new Promise((resolve) => source.once('close', resolve));
        const events = [];
        source.on('data', () => events.push('data'));
        source.on('readable', () => events.push('readable'));
        source.on('finish', () => events.push('finish'));
        source.once(event, () => {
          if (action === 'cancel') writer.abort(failure);
          else throw failure;
        });
        await assert.rejects(writer.commit(), (reason) => reason === failure);
        await closed;
        assert.equal(source.toBuffer(), null);
        assert.deepEqual(events, event === 'data' ? ['data'] : ['data', 'readable']);
        for (const name of ['drain', 'error', 'close']) assert.equal(source.listenerCount(name), 0);
      },
    );
  }
}

test('memory snapshots distinguish a partially filled buffer from a fully drained stream', async () => {
  const size = 1024 * 1024;
  for (const n of [5, size - 1, size, size + 1]) {
    const writer = report();
    const source = writer.stream;
    assert.equal(source.toBuffer(), null);
    // Consume both synchronous writes before the writer enqueues any XLSX bytes.
    source.write(Buffer.alloc(3, 1));
    assert.equal(source.read(2).length, 2);
    source.write(Buffer.alloc(n - 3, 2));
    const snapshot = source.toBuffer();
    assert.equal(snapshot.length, n - 2);
    snapshot[0] = 9;
    const tail = source.read(n);
    assert.equal(tail.length, n - 2);
    assert.equal(tail[0], 1);
    assert.equal(tail.at(-1), 2);
    if (n === size) assert.equal(source.toBuffer(), null);
    else assert.deepEqual(source.toBuffer(), Buffer.alloc(0));
    assert.equal(source.read(0).length, 0);
    assert.equal(source.toBuffer(), null);
    await writer.commit();
    await check(source.read());
    assert.equal(source.toBuffer(), null);
  }
});
