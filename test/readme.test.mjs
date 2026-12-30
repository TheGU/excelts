import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { promisify } from 'node:util';

test('the examples of the README run one after another', async () => {
  const text = await readFile('README.md', 'utf8');
  // npm shows the first 64 kB.
  assert.ok(Buffer.byteLength(text) < 60000);
  const library = JSON.stringify(new URL('../lib/index.js', import.meta.url).href);
  const folder = await mkdtemp(join(tmpdir(), 'readme-'));
  try {
    const names = [...text.matchAll(/```js\n(.*?)```/gs)].map(([, code], index) => ({
      name: `example${index}.mjs`,
      code: code.replace("'@thegu/excelts'", library),
    }));
    assert.ok(names.length > 5);
    for (const { name, code } of names) await writeFile(join(folder, name), code);
    await writeFile(
      join(folder, 'all.mjs'),
      names.map(({ name }) => `await import('./${name}');\n`).join(''),
    );
    const { stdout } = await promisify(execFile)(process.execPath, ['all.mjs'], { cwd: folder });
    // Each output stands in a comment of the example.
    const expected = [...text.matchAll(/console\.log\(.*\); \/\/ (.*)/g)].map(([, line]) => line);
    assert.deepEqual(stdout.trim().split('\n'), expected);
  } finally {
    await rm(folder, { recursive: true, force: true });
  }
});
