import assert from 'node:assert/strict';
import test from 'node:test';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import * as ExcelTS from '@thegu/excelts';
import { browserScript } from './browser-vm.mjs';

for (const file of [
  'dist/excelts.js',
  'dist/excelts.min.js',
  'dist/excelts.bare.js',
  'dist/excelts.bare.min.js',
]) {
  test(file + ' supports CommonJS without changing the global or the Node adapter', async () => {
    const path = '@thegu/excelts/' + file;
    const before = globalThis.ExcelTS;
    const api = createRequire(import.meta.url)(path);
    assert.equal(typeof api.Workbook, 'function');
    assert.equal((await import(path)).default, api);
    assert.equal(globalThis.ExcelTS, before);
    assert.notEqual(api.Workbook, ExcelTS.Workbook);
    const book = new api.Workbook();
    book.addWorksheet('Items').addRow(['Tea', 3]);
    const bytes = await book.xlsx.writeBuffer();
    assert.equal(Buffer.isBuffer(bytes), false);
    const copy = await new ExcelTS.Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet().getCell('A1').value, 'Tea');
    await assert.rejects(book.xlsx.readFile('unavailable.xlsx'), /requires Node/);
  });

  test(file + ' registers an anonymous AMD module without installing a global', async () => {
    const path = createRequire(import.meta.url).resolve('@thegu/excelts/' + file);
    const { api } = browserScript(path, 'ExcelTS', 'amd');
    const book = new api.Workbook();
    book.addWorksheet('Items').addRow([42]);
    const copy = await new api.Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.equal(copy.getWorksheet().getCell('A1').value, 42);
  });

  test(file + ' exposes the public exports and round-trips browser bytes', async () => {
    const specifier = '@thegu/excelts/' + file;
    const resolved = createRequire(import.meta.url).resolve(specifier);
    assert.equal(resolved, fileURLToPath(new URL('../' + file, import.meta.url)));
    assert.equal(resolved, fileURLToPath(import.meta.resolve(specifier)));
    const { api, Bytes } = browserScript(resolved);
    assert.deepEqual(Object.keys(api).sort(), Object.keys(ExcelTS).sort());
    assert.equal(api.Workbook, api.default.Workbook);
    const book = new api.Workbook();
    book.addWorksheet('Items').addRow(['Tea', 3]);
    const bytes = await book.xlsx.writeBuffer();
    assert.ok(bytes instanceof Bytes);
    const copy = new api.Workbook();
    await copy.xlsx.load(bytes);
    assert.equal(copy.getWorksheet('Items').getCell('B1').value, 3);
    for (const input of [
      new Blob([bytes]),
      Array.from(bytes),
      Promise.resolve(new Blob([bytes])),
    ]) {
      const loaded = await new api.Workbook().xlsx.load(input);
      assert.equal(loaded.getWorksheet('Items').getCell('B1').value, 3);
    }
    await assert.rejects(copy.xlsx.readFile('unavailable.xlsx'), /requires Node/);
  });
}
