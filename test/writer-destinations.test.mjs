import assert from 'node:assert/strict';
import { PassThrough, Writable } from 'node:stream';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

const { WorkbookWriter } = stream.xlsx;
function failPath() {
  assert.fail('looked up an unused filename');
}
async function write(writer) {
  writer.addWorksheet('Original').addRow([17]).commit();
  await writer.commit();
}
async function check(bytes) {
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet('Original').getCell('A1').value, 17);
}

test('a writer captures the supplied output once without resolving the fallback filename', async () => {
  const sink = new PassThrough();
  const blocks = [];
  sink.on('data', (block) => blocks.push(block));
  let reads = 0;
  const writer = new WorkbookWriter({
    get stream() {
      reads++;
      return sink;
    },
    get filename() {
      return failPath();
    },
  });
  assert.equal(writer.stream, sink);
  await write(writer);
  assert.equal(reads, 1);
  await check(Buffer.concat(blocks));
});

test('an empty filename uses the in-memory writer and is read only once', async () => {
  let reads = 0;
  const writer = new WorkbookWriter({
    get filename() {
      reads++;
      return '';
    },
  });
  await write(writer);
  assert.equal(reads, 1);
  await check(writer.stream.read());
});

test('null options and a null filename select the in-memory writer', async () => {
  for (const options of [null, { filename: null }, { stream: null, filename: null }]) {
    const writer = new WorkbookWriter(options);
    await write(writer);
    await check(writer.stream.read());
  }
});

test('a selected path getter can fail and an aborted writer skips both destinations', () => {
  const error = new Error('unavailable path');
  assert.throws(
    () =>
      new WorkbookWriter({
        get filename() {
          throw error;
        },
      }),
    (reason) => reason === error,
  );
  const reason = new Error('cancelled');
  assert.throws(
    () =>
      new WorkbookWriter({
        signal: AbortSignal.abort(reason),
        get stream() {
          assert.fail('unexpected stream lookup');
        },
        get filename() {
          return failPath();
        },
      }),
    (error) => error === reason,
  );
});

test('a broken sink cannot redirect the workbook to a filename', async () => {
  const error = new Error('write failed');
  const sink = new Writable({
    write(_chunk, _encoding, done) {
      done(error);
    },
  });
  const writer = new WorkbookWriter({
    stream: sink,
    get filename() {
      return failPath();
    },
  });
  await assert.rejects(write(writer), (reason) => reason === error);
  assert.throws(
    () =>
      new WorkbookWriter({
        stream: {},
        get filename() {
          return failPath();
        },
      }),
    TypeError,
  );
});

test('cancellation while selecting output prevents fallback access and listener installation', () => {
  for (const mode of ['stream', 'absent', 'filename']) {
    const sink = new PassThrough();
    const controller = new AbortController();
    const reason = new Error('cancelled during ' + mode);
    assert.throws(
      () =>
        new WorkbookWriter({
          signal: controller.signal,
          get stream() {
            if (mode === 'filename') return undefined;
            controller.abort(reason);
            return mode === 'stream' ? sink : undefined;
          },
          get filename() {
            if (mode !== 'filename') return failPath();
            controller.abort(reason);
            return '';
          },
        }),
      (error) => error === reason,
    );
    assert.equal(sink.listenerCount('close'), 0);
    assert.equal(sink.listenerCount('error'), 0);
    assert.equal(sink.destroyed, false);
  }
});
