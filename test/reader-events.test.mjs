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
