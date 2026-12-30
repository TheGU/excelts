import assert from 'node:assert/strict';
import { Readable, Stream, Writable } from 'node:stream';
import { setImmediate as tick } from 'node:timers/promises';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

const xml =
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
  '<row r="1"><c r="A1"><v>42</v></c><c r="B1" t="inlineStr"><is><t>梅🚀</t></is></c></row>' +
  '<row r="3"><c r="A3"><v>7</v></c></row></sheetData></worksheet>';
const bytes = Buffer.from(xml);
const legacy = () => Object.assign(new Stream(), { readable: true });
function reader(key, source, options = {}) {
  return new stream.xlsx.WorksheetReader({
    workbook: new Workbook(),
    id: 3,
    [key]: source,
    options: { worksheets: 'emit', ...options },
  });
}

for (const key of ['entry', 'iterator']) {
  test(
    key + ' preserves a legacy XML source, reads mixed chunks and releases listeners',
    async () => {
      const source = legacy();
      const sheet = reader(key, source, { limits: { maxInputBytes: bytes.length } });
      assert.equal(sheet.iterator, source);
      assert.deepEqual(source.eventNames(), []);
      const events = [];
      sheet.on('row', (row) => events.push([row.number, ...row.values.slice(1)]));
      sheet.on('finished', () => events.push('finished'));
      const reading = sheet.read();
      source.emit('data', bytes.subarray(0, 16));
      const split = xml.indexOf('🚀') + 1;
      source.emit('data', xml.slice(16, split));
      source.emit('data', xml.slice(split));
      source.emit('end');
      await reading;
      await tick();
      assert.deepEqual(events, [[1, 42, '梅🚀'], [3, 7], 'finished']);
      assert.equal(sheet.iterator, source);
      assert.deepEqual(source.eventNames(), []);
      await assert.rejects(sheet.read(), /no longer available/);
    },
  );
  test(key + ' keeps exact UTF-8 budgets for standalone XML supplied as text', async () => {
    for (const limit of ['maxEntryBytes', 'maxExpandedBytes', 'maxInputBytes']) {
      const source = Readable.from([xml]);
      const sheet = reader(key, source, { limits: { [limit]: bytes.length - 1 } });
      assert.equal(sheet.iterator, source);
      await assert.rejects(sheet.read(), { code: 'LIMIT', limit });
    }
  });
}

test('standalone XML checks cancellation between rows decoded from the same chunk', async () => {
  for (const events of [false, true]) {
    const controller = new AbortController();
    const sheet = reader('entry', Readable.from([xml]), { signal: controller.signal });
    const seen = [];
    const take = (row) => {
      seen.push(row.number);
      controller.abort();
    };
    if (events) {
      sheet.on('row', take);
      sheet.on('finished', () => seen.push('finished'));
      await assert.rejects(sheet.read(), { code: 'ABORTED' });
    } else {
      await assert.rejects(
        async () => {
          for await (const row of sheet) take(row);
        },
        { code: 'ABORTED' },
      );
    }
    assert.deepEqual(seen, [1]);
  }
});

test('legacy worksheet reads stop on abort, timeout, early return or source failure', async () => {
  for (const action of ['abort', 'timeout', 'return', 'error', 'close']) {
    const source = legacy();
    let stopped = 0;
    source.destroy = () => {
      stopped++;
    };
    const signal = new AbortController();
    const sheet = reader('iterator', source, {
      signal: signal.signal,
      limits: { timeoutMs: action === 'timeout' ? 50 : 10000 },
    });
    const iterator = sheet[Symbol.asyncIterator]();
    const pending = iterator.next();
    const failure = new Error('source failed');
    if (action === 'abort') signal.abort();
    if (action === 'error') source.emit('error', failure);
    if (action === 'close') source.emit('close');
    if (action === 'return') {
      source.emit('data', bytes);
      assert.equal((await pending).value.getCell(1).value, 42);
      await iterator.return();
    } else {
      await assert.rejects(
        pending,
        (error) => {
          if (action === 'error') return error === failure;
          if (action === 'timeout') return error.limit === 'timeoutMs';
          return error.code === (action === 'abort' ? 'ABORTED' : 'ERR_STREAM_PREMATURE_CLOSE');
        },
        action,
      );
    }
    await tick();
    assert.deepEqual(source.eventNames(), [], action);
    if (action !== 'close') assert.equal(stopped, 1, action);
  }
});

test('a direct worksheet rejects missing and wrong-direction inputs and never opens on pre-abort', async () => {
  const sink = new Writable({
    write(_chunk, _encoding, done) {
      done();
    },
  });
  for (const input of [
    undefined,
    null,
    new Stream(),
    sink,
    'file.xml',
    {},
    { [Symbol.asyncIterator]: null },
  ])
    assert.throws(() => reader('entry', input), TypeError);
  sink.destroy();
  const source = legacy();
  let opened = false;
  source.pipe = () => {
    opened = true;
  };
  const sheet = reader('iterator', source, { signal: AbortSignal.abort() });
  await assert.rejects(sheet.read(), { code: 'ABORTED' });
  assert.equal(opened, false);
  assert.deepEqual(source.eventNames(), []);
});
