import assert from 'node:assert/strict';
import { Readable, Stream } from 'node:stream';
import { setImmediate as tick } from 'node:timers/promises';
import test from 'node:test';
import { Workbook, ModelContainer } from '@thegu/excelts';

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const start = '<sst xmlns="' + main + '" count="1"><si><t>';
const end = '</t></si></sst>';
const value = '楽🚀';
const xml = start + value + end;
const sizes = ['maxInputBytes', 'maxEntryBytes', 'maxExpandedBytes'];

for (const Owner of [Workbook, ModelContainer]) {
  test(
    Owner.name + ' standalone shared strings join UTF-16 pairs and honor each UTF-8 byte limit',
    async () => {
      const adapter = new Owner().xlsx;
      const exact = Buffer.byteLength(xml);
      const parts = [Buffer.from(start), '楽\ud83d', '', new Uint8Array(), '\ude80', end];
      for (const name of sizes) {
        const result = await adapter.parseSharedStrings(Readable.from(parts), {
          limits: { [name]: exact },
        });
        assert.deepEqual(result, { count: 1, values: [value] });
        await assert.rejects(
          adapter.parseSharedStrings(Readable.from(parts), { limits: { [name]: exact - 1 } }),
          { code: 'LIMIT', limit: name },
        );
      }
      const long = 'x'.repeat(4095 - start.length) + '🚀' + 'y'.repeat(8200);
      const strings = await adapter.parseSharedStrings(Readable.from([start + long + end]));
      assert.equal(strings.values[0], long);
    },
  );
}

test('standalone XML rejects unpaired text, unfinished bytes and binary chunks across a surrogate pair', async () => {
  const { xlsx } = new Workbook();
  for (const parts of [
    [start, '\ud800', end],
    [start, '\udc00', end],
    [start, '\ud800'],
    [start, Buffer.from([0xc3]), end],
    [start, '\ud800', Buffer.from('x'), '\udc00', end],
  ])
    await assert.rejects(xlsx.parseSharedStrings(Readable.from(parts)), { code: 'XML' });
  await assert.rejects(xlsx.parseSharedStrings(Readable.from([start, 12, end])), TypeError);
  await assert.rejects(xlsx.parseWorkbook('file.xml'), TypeError);
  await assert.rejects(xlsx.read(Readable.from([xml])), TypeError);
});

test('legacy part bytes preserve visible ranges and release listeners on completion or failure', async () => {
  const { xlsx } = new Workbook();
  for (const tooSmall of [false, true]) {
    const source = Object.assign(new Stream(), { readable: true });
    const bytes = Buffer.from('**' + xml + '**').subarray(2, -2);
    const pending = xlsx.parseSharedStrings(source, {
      limits: { maxInputBytes: bytes.length - Number(tooSmall) },
    });
    source.emit('data', bytes);
    if (tooSmall) await assert.rejects(pending, { code: 'LIMIT', limit: 'maxInputBytes' });
    else {
      source.emit('end');
      assert.equal((await pending).values[0], value);
    }
    await tick();
    assert.deepEqual(source.eventNames(), []);
  }
});

test('standalone text streams cancel pending reads without losing the original failure', async () => {
  const { xlsx } = new Workbook();
  for (const abort of [true, false]) {
    const controller = new AbortController();
    const source = Object.assign(new Stream(), { readable: true });
    const pending = xlsx.parseWorkbook(source, {
      signal: controller.signal,
      limits: { timeoutMs: abort ? 10000 : 50 },
    });
    source.emit('data', '<workbook');
    if (abort) controller.abort();
    await assert.rejects(
      pending,
      abort ? { code: 'ABORTED' } : { code: 'LIMIT', limit: 'timeoutMs' },
    );
    await tick();
    assert.deepEqual(source.eventNames(), []);
  }
});
