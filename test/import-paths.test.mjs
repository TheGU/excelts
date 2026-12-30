import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import test from 'node:test';
import * as root from '@thegu/excelts';

const require = createRequire(import.meta.url);
const paths = ['@thegu/excelts/dist/es5', '@thegu/excelts/dist/es5/index.js'];

for (const path of paths) {
  test(path + ' shares the root API across ESM and CommonJS', async () => {
    assert.equal(await import(path), root);
    const api = require(path);
    assert.equal(api.default, root.default);
    assert.equal(api.Workbook, root.Workbook);
    assert.equal(api.ModelContainer, root.ModelContainer);
    assert.equal(api.config, root.config);
    assert.equal(api.stream, root.stream);
    assert.equal(api.ValueType, root.ValueType);
  });
}

test('a streaming writer and a document reader can use different import paths', async () => {
  const { stream } = require(paths[0]);
  const { Workbook } = await import(paths[1]);
  const writer = new stream.xlsx.WorkbookWriter();
  writer.addWorksheet('Report').addRow(['Total', 42]).commit();
  await writer.commit();
  const book = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(book.getWorksheet('Report').getCell('B1').value, 42);
});

test('compatibility aliases keep internal module paths private', async () => {
  const path = '@thegu/excelts/dist/es5/doc/workbook';
  const error = { code: 'ERR_PACKAGE_PATH_NOT_EXPORTED' };
  assert.throws(() => require.resolve(path), error);
  await assert.rejects(import(path), error);
});
