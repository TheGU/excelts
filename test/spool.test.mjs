import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readdirSync, rmSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createSpool, createWorksheetBuffer } from '../lib/platform/spool-node.js';

test('spool preserves UTF-8 order in memory and after spill, then cleans up', async () => {
  const base = mkdtempSync(join(tmpdir(), 'spool-test-'));
  try {
    const spool = createSpool(base);
    spool.append('hello🌍');
    spool.append('x'.repeat(70_000));
    assert.equal(readdirSync(base).length, 1);
    spool.end();
    const chunks = [];
    for await (const chunk of spool.read()) chunks.push(Buffer.from(chunk));
    assert.equal(Buffer.concat(chunks).toString(), 'hello🌍' + 'x'.repeat(70_000));
    assert.deepEqual(readdirSync(base), []);
    assert.throws(() => spool.append('x'));
    spool.dispose();
  } finally {
    rmSync(base, { recursive: true, force: true });
  }
});

test('spool cleanup covers explicit disposal and short reads of multiple flushes', async () => {
  const base = mkdtempSync(join(tmpdir(), 'spool-test-'));
  try {
    for (const early of [false, true]) {
      const spool = createSpool(base);
      for (let i = 0; i < 300; i++) spool.append('A'.repeat(2048));
      spool.end();
      if (early)
        for await (const chunk of spool.read()) {
          assert.ok(chunk.length > 0);
          break;
        }
      spool.dispose();
      spool.dispose();
      assert.deepEqual(readdirSync(base), []);
    }
  } finally {
    rmSync(base, { recursive: true, force: true });
  }
});

test('a spool hands released blocks to a waiting reader and reuses its file', async () => {
  const base = mkdtempSync(join(tmpdir(), 'spool-test-'));
  const fileSize = () =>
    readdirSync(base).reduce((sum, dir) => sum + statSync(join(base, dir, 'spool')).size, 0);
  try {
    const block = 64 * 1024;
    const spool = createSpool(base);
    const chunks = [];
    const next = async () => {
      const { value, done } = await reader.next();
      if (value) chunks.push(Buffer.from(value));
      return done ? undefined : value.length;
    };
    const reader = spool.read();
    assert.equal(spool.started, false);
    let waiting = next();
    // Unreleased bytes stay with the writer, in memory for up to one block.
    spool.append(Buffer.alloc(block, 1));
    await Promise.resolve();
    assert.equal(spool.started, false);
    // The next byte moves the full block straight to the reader.
    spool.append(Buffer.of(2), block);
    assert.equal(spool.started, true);
    assert.equal(await waiting, block);
    assert.deepEqual(readdirSync(base), []);
    // Without a waiting reader the backlog goes to disk.
    spool.append(Buffer.alloc(3 * block, 3), 2 * block + 5);
    assert.equal(fileSize(), 3 * block);
    assert.equal(await next(), block);
    assert.equal(await next(), 5);
    waiting = next();
    await Promise.resolve();
    assert.equal(chunks.length, 3);
    spool.release(4 * block + 1);
    assert.deepEqual([await waiting, await next(), await next()], [block, block - 5, 1]);
    assert.equal(fileSize(), 0);
    // A release inside the block in memory leaves the rest in place.
    spool.append('first second', spool.size + 6);
    assert.equal(await next(), 6);
    // The file starts over at zero.
    spool.append(Buffer.alloc(2 * block, 4), Infinity);
    assert.equal(fileSize(), 2 * block);
    waiting = [await next(), await next(), await next(), next()];
    spool.end();
    assert.deepEqual(await Promise.all(waiting), [block, block, 6, undefined]);
    const expected = [Buffer.alloc(block, 1), Buffer.of(2), Buffer.alloc(3 * block, 3)];
    expected.push(Buffer.from('first second'), Buffer.alloc(2 * block, 4));
    assert.ok(Buffer.concat(chunks).equals(Buffer.concat(expected)));
    assert.equal(spool.size, 6 * block + 13);
    assert.deepEqual(readdirSync(base), []);
  } finally {
    rmSync(base, { recursive: true, force: true });
  }
});

test('disposing a spool ends a waiting reader', async () => {
  const spool = createSpool();
  spool.append('unreleased');
  const waiting = spool.read().next();
  spool.dispose();
  assert.deepEqual(await waiting, { value: undefined, done: true });
  assert.equal(spool.started, false);
});

test('worksheet buffer retains exact blocks and clears private cork spill after inspection', () => {
  const base = mkdtempSync(join(tmpdir(), 'worksheet-buffer-'));
  try {
    const view = createWorksheetBuffer(base);
    const bytes = Buffer.alloc(view.bufSize, 65);
    assert.equal(view.snapshot(), null);
    view.append(bytes, false);
    assert.deepEqual(view.snapshot(), bytes);
    view.append(Uint8Array.of(42), false);
    assert.deepEqual(view.snapshot(), Buffer.of(42));
    assert.deepEqual(readdirSync(base), []);
    view.append(bytes, true);
    assert.equal(readdirSync(base).length, 1);
    const copy = view.snapshot();
    copy.fill(0);
    view.append(bytes, true);
    assert.deepEqual(view.snapshot(), Buffer.concat([Buffer.of(42), bytes, bytes]));
    view.clear();
    assert.deepEqual(readdirSync(base), []);
    assert.equal(view.snapshot(), null);
    view.append(Buffer.concat([bytes, bytes, Buffer.of(45)]), false);
    assert.deepEqual(view.snapshot(), Buffer.of(45));
    view.clear();
  } finally {
    rmSync(base, { recursive: true, force: true });
  }
});

test('reads span spilled blocks without consuming appended or overwritten snapshot bytes', () => {
  const base = mkdtempSync(join(tmpdir(), 'worksheet-read-'));
  try {
    const view = createWorksheetBuffer(base);
    const block = Buffer.alloc(view.bufSize, 65);
    const first = Buffer.concat([block, Buffer.alloc(view.bufSize, 66), Buffer.from('end')]);
    view.append(first, true);
    const part = view.read(view.bufSize - 1);
    assert.deepEqual(part, block.subarray(1));
    part.fill(0);
    assert.deepEqual(view.read(4), Buffer.from('ABBB'));
    assert.deepEqual(view.snapshot(), first.subarray(view.bufSize + 3));
    view.append(block, true);
    const all = Buffer.concat([first, block]);
    const pos = view.bufSize + 3;
    assert.deepEqual(view.read(2 * view.bufSize - 3), all.subarray(pos, 3 * view.bufSize));
    assert.deepEqual(readdirSync(base), []);
    assert.deepEqual(view.snapshot(), Buffer.from('AAA'));
    assert.deepEqual(view.read(), Buffer.from('AAA'));
    assert.equal(view.snapshot(), null);
    view.clear();
  } finally {
    rmSync(base, { recursive: true, force: true });
  }
});

test('sized reads retain the current write position through exact rollover and uncorked spill', () => {
  const view = createWorksheetBuffer();
  const block = Buffer.alloc(view.bufSize, 65);
  view.append('hello', false);
  assert.deepEqual(view.read(10), Buffer.from('hello'));
  assert.deepEqual(view.snapshot(), Buffer.alloc(0));
  view.append(block.subarray(5), false);
  assert.deepEqual(view.read(view.bufSize), block.subarray(5));
  assert.equal(view.snapshot(), null);
  view.append('hello', false);
  assert.deepEqual(view.read(2), Buffer.from('he'));
  view.append(block, false);
  assert.deepEqual(view.snapshot(), block.subarray(0, 5));
  assert.deepEqual(view.read(0), block.subarray(0, 5));
  assert.equal(view.snapshot(), null);
});
