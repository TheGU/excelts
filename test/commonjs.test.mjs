import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, join, relative } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { compileFunction, createContext, runInContext } from 'node:vm';
import { build } from 'esbuild';
import * as ExcelTS from '@thegu/excelts';

const root = fileURLToPath(new URL('..', import.meta.url));
const require = createRequire(import.meta.url);

// The file that a resolver with exactly these conditions selects for require().
async function selected(path, conditions) {
  const { metafile } = await build({
    stdin: { contents: `require(${JSON.stringify(path)})`, resolveDir: root },
    conditions,
    platform: 'neutral',
    bundle: true,
    write: false,
    metafile: true,
    logLevel: 'silent',
    plugins: [
      {
        name: 'entry only',
        setup({ onLoad }) {
          onLoad({ filter: /\.c?js$/ }, () => ({ contents: '' }));
        },
      },
    ],
  });
  return Object.keys(metafile.inputs).filter((name) => name !== '<stdin>');
}

for (const path of ['', '/dist/es5', '/dist/es5/index.js'].map((name) => '@thegu/excelts' + name))
  test(path + ' has a CommonJS file for tools that cannot require an ES module', async () => {
    // Jest with the environments node and jsdom.
    assert.deepEqual(await selected(path, ['node', 'node-addons']), ['dist/excelts.cjs']);
    assert.deepEqual(await selected(path, ['browser']), ['dist/excelts.bare.js']);
    // Bundlers, and Node itself, which keeps one implementation for import and require.
    assert.deepEqual(await selected(path, ['module', 'node']), ['lib/index.js']);
    assert.deepEqual(await selected(path, ['module', 'browser']), ['lib/index.js']);
    assert.equal(relative(root, require.resolve(path)), join('lib', 'index.js'));
    assert.equal(require(path).Workbook, ExcelTS.Workbook);
  });

test('the CommonJS file works in a context of its own, as in Jest', async () => {
  const path = join(root, 'dist/excelts.cjs');
  // Jest gives a context the globals of Node, and shares the types of binary data.
  const context = createContext();
  const own = new Set(runInContext('Object.getOwnPropertyNames(globalThis)', context));
  for (const name of Object.getOwnPropertyNames(globalThis))
    if (!own.has(name) && !name.endsWith('Storage')) context[name] = globalThis[name];
  Object.assign(context, { ArrayBuffer, Uint8Array });
  const module = { exports: {} };
  const parameters = ['module', 'exports', 'require', '__filename', '__dirname'];
  compileFunction(await readFile(path, 'utf8'), parameters, {
    filename: path,
    parsingContext: context,
  })(module, module.exports, createRequire(path), path, dirname(path));
  const api = module.exports;
  assert.deepEqual(Object.keys(api).sort(), Object.keys(ExcelTS).sort());
  assert.notEqual(api.Workbook, ExcelTS.Workbook);

  const folder = await mkdtemp(join(tmpdir(), 'commonjs-'));
  try {
    const file = join(folder, 'book.xlsx');
    const book = new api.Workbook();
    book.addWorksheet('Items').addRow(['Tea', 3]);
    await book.xlsx.writeFile(file, { password: 'secret' });
    const copy = await new ExcelTS.Workbook().xlsx.readFile(file, { password: 'secret' });
    assert.equal(copy.getWorksheet('Items').getCell('B1').value, 3);

    const writer = new api.stream.xlsx.WorkbookWriter({ filename: file });
    writer.addWorksheet('Rows').addRow([5]).commit();
    await writer.commit();
    const values = [];
    for await (const sheet of new api.stream.xlsx.WorkbookReader(file))
      for await (const row of sheet) values.push(row.getCell(1).value);
    assert.deepEqual(values, [5]);

    const text = join(folder, 'book.csv');
    await copy.csv.writeFile(text);
    const sheet = await new api.Workbook().csv.readFile(text);
    assert.equal(sheet.getCell('A1').value, 'Tea');
  } finally {
    await rm(folder, { recursive: true, force: true });
  }
});
