import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createSpool } from '../dist/platform/spool-node.js';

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
