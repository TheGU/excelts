import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readdirSync, rmSync } from 'node:fs';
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
