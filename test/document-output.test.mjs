import test from 'node:test';
import assert from 'node:assert/strict';
import { Writable } from 'node:stream';
import { Workbook } from '@thegu/excelts';

const deferred = () => {
  let resolve;
  const promise = new Promise((done) => (resolve = done));
  return { promise, resolve };
};

const listenerCounts = (stream) =>
  new Map(stream.eventNames().map((name) => [name, stream.listenerCount(name)]));

const workbook = () => {
  const book = new Workbook();
  book.addWorksheet().addRow(['value']);
  return book;
};

test(
  'buffered XLSX and CSV writes reject closed destinations and detach observers',
  { timeout: 3000 },
  async () => {
    for (const method of ['xlsx', 'csv']) {
      for (const state of ['ended', 'destroyed']) {
        const sink = new Writable({
          write(_chunk, _encoding, done) {
            done();
          },
        });
        if (state === 'ended') sink.end();
        else sink.destroy();
        await new Promise((resolve) => sink.once('close', resolve));
        const baseline = listenerCounts(sink);
        await assert.rejects(workbook()[method].write(sink), /closed/);
        assert.deepEqual(listenerCounts(sink), baseline);
        await assert.rejects(workbook()[method].write(sink), /closed/);
      }
    }
  },
);

test(
  'CSV write rejects sink errors and early completion during an async transform without late writes',
  { timeout: 3000 },
  async () => {
    for (const event of ['error', 'close', 'finish']) {
      const entered = deferred();
      const release = deferred();
      let writes = 0;
      const sink = new Writable({
        write(_chunk, _encoding, done) {
          writes++;
          done();
        },
      });
      // A caller's listener must remain registered after the operation settles.
      sink.on('error', () => {});
      const baseline = listenerCounts(sink);
      const pending = workbook().csv.write(sink, {
        formatterOptions: {
          transform: async (row) => {
            entered.resolve();
            await release.promise;
            return row;
          },
        },
      });
      await entered.promise;
      const failure = new Error('destination failed');
      if (event === 'error') sink.emit('error', failure);
      else if (event === 'finish') sink.end();
      else sink.destroy();
      if (event === 'error') await assert.rejects(pending, (error) => error === failure);
      else await assert.rejects(pending, /closed/);
      release.resolve();
      await new Promise((resolve) => setImmediate(resolve));
      assert.equal(writes, 0);
      assert.deepEqual(listenerCounts(sink), baseline);
    }
  },
);

test(
  'buffered CSV preparation rejection does not write and cleans up listeners',
  { timeout: 3000 },
  async () => {
    let writes = 0;
    const sink = new Writable({
      write(_chunk, _encoding, done) {
        writes++;
        done();
      },
    });
    const baseline = listenerCounts(sink);
    const failure = new Error('transform failed');
    await assert.rejects(
      workbook().csv.write(sink, {
        formatterOptions: {
          transform: () => {
            throw failure;
          },
        },
      }),
      (error) => error === failure,
    );
    assert.equal(writes, 0);
    assert.deepEqual(listenerCounts(sink), baseline);
  },
);

test(
  'buffered XLSX and CSV writes finish after a slow sink drains',
  { timeout: 3000 },
  async () => {
    for (const method of ['xlsx', 'csv']) {
      const entered = deferred();
      const release = deferred();
      const sink = new Writable({
        write(_chunk, _encoding, done) {
          entered.resolve();
          release.promise.then(() => done());
        },
      });
      let settled = false;
      const pending = workbook()
        [method].write(sink)
        .then(() => {
          settled = true;
        });
      await entered.promise;
      assert.equal(settled, false);
      release.resolve();
      await pending;
      assert.equal(settled, true);
    }
  },
);

test(
  'Node destroy errors take precedence over a formatter completing on the same tick',
  { timeout: 3000 },
  async () => {
    for (const rejects of [true, false]) {
      const sink = new Writable({
        write() {
          assert.fail('unexpected write');
        },
      });
      const original = new Error('sink failed');
      const baseline = listenerCounts(sink);
      const pending = workbook().csv.write(sink, {
        formatterOptions: {
          transform: async (row) => {
            await Promise.resolve();
            sink.destroy(original);
            if (rejects) throw new Error('formatter also failed');
            return row;
          },
        },
      });
      await assert.rejects(pending, (error) => error === original);
      assert.deepEqual(listenerCounts(sink), baseline);
    }
  },
);

test(
  'failed XLSX preparation leaves the same sink available for retry',
  { timeout: 3000 },
  async () => {
    const chunks = [];
    const sink = new Writable({
      write(bytes, _encoding, done) {
        chunks.push(bytes);
        done();
      },
    });
    const book = workbook();
    const baseline = listenerCounts(sink);
    await assert.rejects(book.xlsx.write(sink, { zip: { compression: 'bad' } }), /compression/);
    assert.deepEqual(listenerCounts(sink), baseline);
    assert.equal(sink.writableEnded, false);
    assert.equal(chunks.length, 0);
    await book.xlsx.write(sink);
    assert.deepEqual(listenerCounts(sink), baseline);
    await assert.rejects(book.csv.write(sink), /closed/);
    const copy = await new Workbook().xlsx.load(Buffer.concat(chunks));
    assert.equal(copy.getWorksheet().getCell('A1').value, 'value');
  },
);
