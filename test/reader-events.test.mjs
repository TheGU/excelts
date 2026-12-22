import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Readable } from 'node:stream';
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
