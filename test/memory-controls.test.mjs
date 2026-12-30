import test from 'node:test';
import assert from 'node:assert/strict';
import { Writable } from 'node:stream';
import { finished } from 'node:stream/promises';
import { Workbook, stream } from '@thegu/excelts';

function largeReport(options) {
  const writer = new stream.xlsx.WorkbookWriter({ zip: { store: true }, ...options });
  const sheet = writer.addWorksheet('Rows');
  for (let i = 1; i <= 130; i++) sheet.addRow([i, 'a'.repeat(2048)]).commit();
  return writer;
}

test(
  'corked memory output cannot block commit at the writable high water mark',
  { timeout: 15000 },
  async () => {
    const writer = largeReport();
    const source = writer.stream;
    source.cork();
    let count = 0;
    source.on('data', (chunk) => {
      assert.ok(Buffer.isBuffer(chunk));
      count += chunk.length;
    });
    const timer = setTimeout(() => writer.abort(new Error('cork blocked commit')), 10000);
    try {
      await writer.commit();
      const bytes = source.read();
      assert.ok(bytes.length > source.writableHighWaterMark);
      assert.equal(count, bytes.length);
      assert.equal(source.corked, true);
      const copy = await new Workbook().xlsx.load(bytes);
      assert.equal(copy.getWorksheet('Rows').getCell('A130').value, 130);
    } finally {
      clearTimeout(timer);
    }
  },
);

test('memory controls preserve binary reads across repeated state changes', async () => {
  const writer = largeReport();
  const source = writer.stream;
  assert.equal(source.bufSize, 1024 * 1024);
  assert.equal(source.batch, false);
  assert.equal(source.corked, false);
  source.cork();
  source.cork();
  source.uncork();
  assert.equal(source.corked, false);
  assert.equal(source.encoding, null);
  source.setEncoding('utf8');
  source.once('data', () => {
    assert.equal(source.encoding, 'utf8');
    source.cork();
    source.setEncoding('base64');
  });
  source.once('readable', () => {
    assert.equal(source.corked, true);
    source.uncork();
  });
  await writer.commit();
  assert.equal(source.encoding, 'base64');
  assert.equal(source.corked, false);
  assert.deepEqual(source.read(4), Buffer.from([80, 75, 3, 4]));
  assert.ok(Buffer.isBuffer(source.read()));
});

test('memory controls do not replace a caller-owned writable or change its cork depth', async () => {
  const sink = new Writable({
    write(_chunk, _encoding, done) {
      done();
    },
  });
  const writer = largeReport({ stream: sink });
  assert.equal(writer.stream, sink);
  sink.cork();
  writer.stream.cork();
  assert.equal(sink.writableCorked, 2);
  sink.uncork();
  sink.uncork();
  await Promise.all([writer.commit(), finished(sink)]);
});
