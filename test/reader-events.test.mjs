import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from 'excelts';

const fresh = () => new stream.xlsx.WorkbookReader('unused.xlsx');

test('listener identity survives duplicates, prepends and removal by the original or raw function', () => {
  const reader = fresh();
  const name = Symbol('progress');
  const calls = [];
  function progress(...args) {
    assert.equal(this, reader);
    calls.push(args);
  }
  const another = () => {};
  assert.equal(reader.setMaxListeners(5).addListener(name, progress), reader);
  reader.prependOnceListener(name, progress).on(name, another).once(name, progress);
  assert.equal(reader.listenerCount(name, progress), 3);
  assert.deepEqual(reader.eventNames(), [name]);
  assert.deepEqual(reader.listeners(name), [progress, progress, another, progress]);
  const [first, second, third, last] = reader.rawListeners(name);
  assert.equal(first.listener, progress);
  assert.equal(second, progress);
  assert.equal(third, another);
  reader.off(name, progress);
  assert.equal(reader.rawListeners(name).includes(last), false);
  reader.removeListener(name, first);
  assert.equal(reader.emit(name, 1, 2), true);
  assert.deepEqual(calls, [[1, 2]]);
  reader.removeAllListeners(name);
  assert.equal(reader.emit(name), false);
  assert.equal(reader.getMaxListeners(), 5);
  assert.throws(() => reader.setMaxListeners(-1), RangeError);
  assert.throws(() => reader.once(name, null), TypeError);
  assert.equal('on' in new Workbook(), false);
});

test('raw once listeners detach before reentry and expose original metadata', () => {
  const reader = fresh();
  const log = [];
  function run() {
    assert.equal(this, reader);
    log.push('run');
    assert.equal(reader.emit('probe'), false);
    return 42;
  }
  for (const signal of ['newListener', 'removeListener']) {
    reader.on(signal, function (name, listener) {
      if (name !== 'probe') return;
      assert.equal(this, reader);
      assert.equal(listener, run);
      log.push(signal);
    });
  }
  reader.once('probe', run);
  const [wrapped] = reader.rawListeners('probe');
  assert.equal(wrapped(), 42);
  assert.equal(wrapped(), undefined);
  assert.deepEqual(log, ['newListener', 'removeListener', 'run']);
  reader.removeAllListeners();
  assert.deepEqual(reader.eventNames(), []);
  const error = new Error('probe');
  assert.throws(
    () => reader.emit('error', error),
    (e) => e === error,
  );
});

test('sheet, hyperlink and completion callbacks receive their public handles', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').value = { text: 'link', hyperlink: 'https://example.org/' };
  sheet.addRow([2]);
  const reader = new stream.xlsx.WorkbookReader(Readable.from([await book.xlsx.writeBuffer()]), {
    hyperlinks: 'emit',
  });
  const log = [];
  let links;
  reader.once('hyperlinks', (value) => {
    links = value;
  });
  reader.prependListener('worksheet', function (target) {
    assert.equal(this, reader);
    assert.ok(Object.isFrozen(target));
    target.on('row', function (row) {
      assert.equal(this, target);
      log.push(row.number);
    });
    target.prependOnceListener('row', () => log.push('first'));
    target.on('finished', function (...args) {
      assert.equal(this, target);
      assert.equal(args.length, 0);
      log.push('sheet');
    });
  });
  reader.once('finished', function (...args) {
    assert.equal(this, reader);
    assert.equal(args.length, 0);
    log.push('book');
  });
  await reader.read();
  links.once('hyperlink', function (link) {
    assert.equal(this, links);
    log.push(link.target);
  });
  await links.read();
  assert.deepEqual(log, ['first', 1, 2, 'sheet', 'book', 'https://example.org/']);
});

async function sheets(edit = (xml) => xml) {
  const book = new Workbook();
  for (const name of ['One', 'Two']) {
    const sheet = book.addWorksheet(name);
    for (let row = 1; row <= 3; row++) sheet.addRow([row]);
  }
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(edit(strFromU8(files[path])));
  return zipSync(files);
}

test('a workbook read continues after a worksheet listener consumed the sheet itself', async () => {
  const bytes = await sheets();
  const consumers = {
    read(sheet, log) {
      sheet.on('row', (row) => log.push(row.number));
      return sheet.read();
    },
    async iterate(sheet, log) {
      for await (const row of sheet) {
        await new Promise((resolve) => setTimeout(resolve, 1));
        log.push(row.number);
      }
    },
    async stop(sheet, log) {
      for await (const row of sheet) {
        log.push(row.number);
        break;
      }
    },
    async parse(sheet, log) {
      for await (const batch of sheet.parse())
        for (const event of batch) log.push(event.value.number);
    },
  };
  for (const [name, consume] of Object.entries(consumers)) {
    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), {});
    const log = [];
    const pending = [];
    reader.on('worksheet', (sheet) => {
      log.push(sheet.name);
      pending.push(consume(sheet, log));
    });
    reader.on('finished', () => log.push('finished'));
    await reader.read();
    await Promise.all(pending);
    const rows = name === 'stop' ? [1] : [1, 2, 3];
    assert.deepEqual(log, ['One', ...rows, 'Two', ...rows, 'finished'], name);
  }
});

test('an error in a sheet that a listener consumes also ends the workbook read', async () => {
  const bytes = await sheets((xml) => xml.replace('r="A2"', 'r="A1"'));
  const consumers = {
    read: (sheet) => sheet.read(),
    async iterate(sheet) {
      for await (const _ of sheet);
    },
  };
  for (const consume of Object.values(consumers)) {
    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), {});
    const names = [];
    let pending;
    reader.on('worksheet', (sheet) => {
      names.push(sheet.name);
      pending = consume(sheet);
      pending.catch(() => {});
    });
    await assert.rejects(reader.read(), { code: 'DATA' });
    await assert.rejects(pending, { code: 'DATA' });
    assert.deepEqual(names, ['One']);
  }
  // As in an ordinary read, an error listener on the sheet handles its failure.
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), {});
  const log = [];
  reader.on('worksheet', (sheet) => {
    sheet.on('error', (error) => log.push(error.code));
    sheet.on('finished', () => log.push(sheet.name));
    sheet.read();
  });
  await reader.read();
  assert.deepEqual(log, ['DATA', 'Two']);
});

test('limits and cancellation end a read whose listener abandoned the sheet', async () => {
  const bytes = await sheets();
  const controller = new AbortController();
  for (const [options, expected] of [
    [{ limits: { timeoutMs: 200 } }, { code: 'LIMIT', limit: 'timeoutMs' }],
    [{ signal: controller.signal }, { code: 'ABORTED' }],
  ]) {
    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), options);
    const names = [];
    // One row, without a call to return().
    reader.on('worksheet', (sheet) => {
      names.push(sheet.name);
      const row = sheet[Symbol.asyncIterator]().next();
      if (options.signal) row.then(() => controller.abort());
    });
    await assert.rejects(reader.read(), expected);
    assert.deepEqual(names, ['One']);
    reader.removeAllListeners('worksheet');
    await reader.read(Readable.from([bytes]), {});
  }
});

test('a second read of a consumed sheet still fails', async () => {
  const reader = new stream.xlsx.WorkbookReader(Readable.from([await sheets()]), {});
  const rejected = [];
  reader.on('worksheet', (sheet) => {
    sheet.read();
    rejected.push(assert.rejects(sheet.read(), /no longer available/));
  });
  await reader.read();
  assert.equal((await Promise.all(rejected)).length, 2);
});

test('Node and reader listener limits stay synchronized on each public handle', async () => {
  const { getMaxListeners, setMaxListeners } = await import('node:events');
  const book = new Workbook();
  book.addWorksheet('Data').getCell('A1').value = { text: 'x', hyperlink: 'https://example.org/' };
  const reader = new stream.xlsx.WorkbookReader(Readable.from([await book.xlsx.writeBuffer()]), {
    hyperlinks: 'emit',
  });
  const handles = [reader];
  reader.on('worksheet', (sheet) => handles.push(sheet));
  reader.on('hyperlinks', (links) => handles.push(links));
  await reader.read();
  assert.equal(handles.length, 3);
  const writer = new stream.xlsx.WorkbookWriter();
  try {
    handles.push(writer.addWorksheet('Stream').stream);
    setMaxListeners(15, ...handles);
    for (const handle of handles) {
      assert.equal(handle.getMaxListeners(), 15);
      assert.equal(getMaxListeners(handle), 15);
      assert.equal(Object.keys(handle).includes('_maxListeners'), false);
      handle.setMaxListeners(0);
      assert.equal(getMaxListeners(handle), 0);
      assert.throws(() => setMaxListeners(-2, handle), RangeError);
      assert.equal(getMaxListeners(handle), 0);
    }
    assert.equal('_maxListeners' in book, false);
    assert.equal('_maxListeners' in book.getWorksheet(), false);
  } finally {
    writer.abort();
  }
});

test('Node event promises and iterators release listeners on errors, abort and return', async () => {
  const { getEventListeners, on, once, listenerCount } = await import('node:events');
  const reader = fresh();
  const reason = new Error('events failed');
  const promise = once(reader, 'ready');
  reader.emit('error', reason);
  await assert.rejects(promise, (error) => error === reason);
  assert.equal(getEventListeners(reader, 'ready').length, 0);
  const controller = new AbortController();
  const pending = once(reader, 'ready', { signal: controller.signal });
  controller.abort();
  await assert.rejects(pending, { name: 'AbortError' });
  assert.equal(listenerCount(reader, 'ready'), 0);
  const iterator = on(reader, 'value');
  reader.emit('value', 1, 2);
  assert.deepEqual(await iterator.next(), { value: [1, 2], done: false });
  await iterator.return();
  assert.deepEqual(reader.eventNames(), []);
});

test('captured listener rejections use the public hook or normal error monitoring', async () => {
  const { EventEmitter, captureRejectionSymbol, errorMonitor } = await import('node:events');
  const { setImmediate } = await import('node:timers/promises');
  const initial = EventEmitter.captureRejections;
  let reader;
  try {
    EventEmitter.captureRejections = true;
    reader = fresh();
  } finally {
    EventEmitter.captureRejections = initial;
  }
  const reason = new Error('rejected listener');
  const calls = [];
  reader.on(errorMonitor, function (error) {
    calls.push(['monitor', this === reader, error]);
  });
  reader.on('error', function (error) {
    calls.push(['error', this === reader, error]);
  });
  reader.on('probe', async () => {
    throw reason;
  });
  reader[captureRejectionSymbol] = function (error, name, ...args) {
    calls.push(['capture', this === reader, error, name, ...args]);
  };
  reader.emit('probe', 'part', 2);
  await setImmediate();
  assert.deepEqual(calls, [['capture', true, reason, 'probe', 'part', 2]]);
  delete reader[captureRejectionSymbol];
  calls.length = 0;
  reader.emit('probe');
  await setImmediate();
  assert.deepEqual(calls, [
    ['monitor', true, reason],
    ['error', true, reason],
  ]);
});
