import assert from 'node:assert/strict';
import test from 'node:test';
import * as ExcelTS from 'excelts';
import { browserScript } from './browser-vm.mjs';

for (const file of ['dist/excelts.js', 'dist/excelts.min.js']) {
  test(file + ' exposes the public exports and round-trips browser bytes', async () => {
    const { api, Bytes } = browserScript(file);
    assert.deepEqual(Object.keys(api).sort(), Object.keys(ExcelTS).sort());
    assert.equal(api.Workbook, api.default.Workbook);
    const book = new api.Workbook();
    book.addWorksheet('Items').addRow(['Tea', 3]);
    const bytes = await book.xlsx.writeBuffer();
    assert.ok(bytes instanceof Bytes);
    const copy = new api.Workbook();
    await copy.xlsx.load(bytes);
    assert.equal(copy.getWorksheet('Items').getCell('B1').value, 3);
    await assert.rejects(copy.xlsx.readFile('unavailable.xlsx'), /requires Node/);
  });
}
