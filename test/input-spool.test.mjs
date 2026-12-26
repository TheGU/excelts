import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { stageInput } from '../lib/platform/input-node.js';
import { Budget, XlsxReadError } from '../lib/xlsx/reader/budget.js';

test('stages iterable chunks for random access and removes temporary data', async () => {
  const base = await mkdtemp(join(tmpdir(), 'input-test-'));
  try {
    const staged = await stageInput(
      (async function* () {
        yield Uint8Array.of(1, 2);
        yield Uint8Array.of(3, 4);
      })(),
      new Budget(),
      base,
    );
    assert.equal(staged.size, 4);
    assert.deepEqual([...(await staged.readUint8Array(1, 2))], [2, 3]);
    assert.deepEqual([...(await staged.readUint8Array(3, 9))], [4]);
    await staged.dispose();
    assert.deepEqual(await readdir(base), []);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('enforces input byte limit and cleans up', async () => {
  const base = await mkdtemp(join(tmpdir(), 'input-test-'));
  try {
    await assert.rejects(
      stageInput(
        (async function* () {
          yield new Uint8Array(3);
        })(),
        new Budget({ limits: { maxInputBytes: 2 } }),
        base,
      ),
      (e) => e instanceof XlsxReadError && e.limit === 'maxInputBytes',
    );
    assert.deepEqual(await readdir(base), []);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('times out a stalled iterator', async () => {
  const base = await mkdtemp(join(tmpdir(), 'input-test-'));
  try {
    await assert.rejects(
      stageInput(
        {
          [Symbol.asyncIterator]() {
            return { next: () => new Promise(() => {}) };
          },
        },
        new Budget({ limits: { timeoutMs: 20 } }),
        base,
      ),
      (e) => e instanceof XlsxReadError && e.limit === 'timeoutMs',
    );
    assert.deepEqual(await readdir(base), []);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

import { PassThrough } from 'node:stream';
test('aborting a stalled Node source releases the input and private storage', async () => {
  const base = await mkdtemp(join(tmpdir(), 'input-test-'));
  try {
    const source = new PassThrough();
    const controller = new AbortController();
    const pending = stageInput(source, new Budget({ signal: controller.signal }), base);
    const waiting = new Promise((resolve) => source.once('newListener', resolve));
    source.write(Uint8Array.of(1));
    await waiting;
    controller.abort();
    await assert.rejects(pending, { code: 'ABORTED' });
    assert.ok(source.destroyed);
    assert.deepEqual(await readdir(base), []);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});

test('a source that closes without a promise keeps the error of the read', async () => {
  const base = await mkdtemp(join(tmpdir(), 'input-test-'));
  try {
    for (const close of [
      () => ({ done: true, value: undefined }),
      () => undefined,
      () => {
        throw new Error('close failed');
      },
      async () => {
        throw new Error('close failed');
      },
    ]) {
      let closed = 0;
      const source = {
        [Symbol.asyncIterator]: () => ({
          next: async () => ({ done: false, value: new Uint8Array(3) }),
          return() {
            closed++;
            return close();
          },
        }),
      };
      await assert.rejects(
        stageInput(source, new Budget({ limits: { maxInputBytes: 2 } }), base),
        (e) => e instanceof XlsxReadError && e.limit === 'maxInputBytes',
      );
      assert.equal(closed, 1);
    }
    assert.deepEqual(await readdir(base), []);
  } finally {
    await rm(base, { recursive: true, force: true });
  }
});
