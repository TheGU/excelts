import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Readable, Stream } from 'node:stream';
import { setImmediate as tick } from 'node:timers/promises';
import test from 'node:test';
import { Workbook, ModelContainer } from 'excelts';

function legacy() {
  return Object.assign(new Stream(), { readable: true });
}

async function archive() {
  const book = new Workbook();
  book.addWorksheet('Data').addRow(['梅', 6]);
  return book.xlsx.writeBuffer();
}

test('legacy XLSX streams accept binary and Base64 chunks and clean up listeners', async () => {
  const raw = await archive();
  for (const base64 of [false, true]) {
    const data = base64 ? Buffer.from(raw.toString('base64')) : raw;
    for (const target of [new Workbook(), new ModelContainer()]) {
      const source = legacy();
      const read = target.xlsx.read(source, { base64 });
      source.emit('data', data.subarray(0, 7));
      source.emit('data', data.subarray(7));
      source.emit('end');
      assert.equal(await read, target);
      const copy = new Workbook();
      copy.model = target.model;
      assert.equal(copy.getWorksheet('Data').getCell('A1').value, '梅');
      assert.equal(copy.getWorksheet('Data').getCell('B1').value, 6);
      await tick();
      assert.deepEqual(source.eventNames(), []);
    }
  }
});

test('legacy CSV streams preserve text and bytes and respect pause and resume', async () => {
  const source = legacy();
  let pauses = 0;
  let resumes = 0;
  let i = 0;
  let paused = false;
  function pump() {
    while (!paused && i < 150) {
      const text = '梅,' + ++i + '\n';
      source.emit('data', i % 2 ? text : Buffer.from(text));
    }
    if (i === 150) source.emit('end');
  }
  source.pause = () => {
    pauses++;
    paused = true;
  };
  source.resume = () => {
    resumes++;
    paused = false;
    pump();
  };
  const read = new Workbook().csv.read(source);
  pump();
  const sheet = await read;
  assert.ok(pauses > 0);
  assert.ok(resumes > 0);
  assert.equal(sheet.rowCount, 150);
  assert.equal(sheet.getCell('A100').value, '梅');
  assert.equal(sheet.getCell('B150').value, 150);
  await tick();
  assert.deepEqual(source.eventNames(), []);
});

for (const format of ['xlsx', 'csv']) {
  test(
    'legacy ' + format + ' source failures, close and cancellation preserve the receiver',
    async () => {
      const book = new Workbook();
      const kept = book.addWorksheet('Kept');
      for (const event of ['error', 'close', 'abort', 'limit', 'throw']) {
        const source = legacy();
        const error = new Error('source failure');
        const controller = new AbortController();
        if (event === 'throw')
          source.pipe = () => {
            throw error;
          };
        let stopped = 0;
        source.destroy = () => {
          stopped++;
        };
        const pending = book[format].read(source, {
          signal: controller.signal,
          limits: { maxInputBytes: 3 },
          maxInputBytes: 3,
        });
        if (event === 'error') source.emit('error', error);
        if (event === 'close') source.emit('close');
        if (event === 'abort') controller.abort(error);
        if (event === 'limit') source.emit('data', Buffer.from('1234'));
        await assert.rejects(
          pending,
          (reason) => {
            if (event === 'error' || event === 'throw') return reason === error;
            if (event === 'close') return reason.code === 'ERR_STREAM_PREMATURE_CLOSE';
            if (event === 'abort')
              return format === 'csv' ? reason === error : reason.code === 'ABORTED';
            return format === 'csv'
              ? reason instanceof RangeError
              : reason.limit === 'maxInputBytes';
          },
          event,
        );
        await tick();
        if (event === 'abort' || event === 'limit') assert.equal(stopped, 1);
        assert.deepEqual(source.eventNames(), [], event);
        assert.deepEqual(book.worksheets, [kept]);
      }
    },
  );
}

test('a document loads with null for its options or for a limit, signal or section list', async (t) => {
  const bytes = await archive();
  const dir = await mkdtemp(join(tmpdir(), 'excelts-null-options-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, 'data.xlsx');
  await writeFile(path, bytes);
  const unset = { ignoreNodes: null, limits: null, maxRows: null, signal: null };
  for (const options of [null, unset]) {
    const book = new Workbook();
    for (const run of [
      () => book.xlsx.load(bytes, options),
      () => book.xlsx.read(Readable.from([bytes]), options),
      () => book.xlsx.readFile(path, options),
    ]) {
      await run();
      assert.equal(book.getWorksheet('Data').getCell('B1').value, 6);
      book.removeWorksheet('Data');
    }
  }
});

test('legacy XLSX deadlines release pending reads and aborted inputs never open', async () => {
  const source = legacy();
  let opened = 0;
  const pipe = source.pipe;
  source.pipe = function (sink) {
    opened++;
    return pipe.call(this, sink);
  };
  const book = new Workbook();
  await assert.rejects(book.xlsx.read(source, { signal: AbortSignal.abort() }), {
    code: 'ABORTED',
  });
  await assert.rejects(book.csv.read(source, { signal: AbortSignal.abort() }), {
    name: 'AbortError',
  });
  assert.equal(opened, 0);
  await assert.rejects(book.xlsx.read(source, { limits: { timeoutMs: 50 } }), {
    code: 'LIMIT',
    limit: 'timeoutMs',
  });
  await tick();
  assert.equal(opened, 1);
  assert.deepEqual(source.eventNames(), []);
});

test('a legacy pipe that both aborts and throws cannot emit an unhandled error', async () => {
  for (const format of ['xlsx', 'csv']) {
    const source = legacy();
    const controller = new AbortController();
    source.pipe = () => {
      controller.abort();
      throw new Error('pipe failed');
    };
    const book = new Workbook();
    await assert.rejects(
      book[format].read(source, { signal: controller.signal }),
      format === 'csv' ? { name: 'AbortError' } : { code: 'ABORTED' },
    );
    await tick();
    assert.deepEqual(source.eventNames(), []);
    assert.deepEqual(book.worksheets, []);
  }
});

test('a CSV row cap stops a legacy source before end and preserves unrelated listeners', async () => {
  const source = legacy();
  const listener = () => {};
  source.on('error', listener);
  let stopped = 0;
  source.destroy = () => {
    stopped++;
  };
  const pending = new Workbook().csv.read(source, { parserOptions: { maxRows: 1 } });
  source.emit('data', '梅,42\n');
  const sheet = await pending;
  await tick();
  assert.equal(stopped, 1);
  assert.equal(sheet.getCell('B1').value, 42);
  assert.deepEqual(source.eventNames(), ['error']);
  assert.deepEqual(source.listeners('error'), [listener]);
});
