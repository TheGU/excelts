import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import * as ExcelTS from '@thegu/excelts';
import { addProtectionExamples, changed, defaults } from './protection-examples.mjs';
if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];
function check(book) {
  for (const name of ['Permissions', 'Permission defaults', 'Removed', 'No password']) {
    const settings = book.getWorksheet(name).sheetProtection;
    if (name === 'Removed') {
      assert.ok(settings == null);
      continue;
    }
    assert.equal(settings.sheet, true);
    for (const [key, value] of Object.entries(defaults)) {
      assert.equal(
        settings[key] ?? value,
        name === 'Permissions' ? changed[key] : value,
        name + ' ' + key,
      );
    }
    if (name === 'No password') {
      assert.equal(settings.spinCount, undefined);
      assert.equal(settings.algorithmName, undefined);
    } else {
      assert.equal(settings.spinCount, 5);
      assert.equal(settings.algorithmName, 'SHA-512');
    }
  }
}
for (const writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new writer.stream.xlsx.WorkbookWriter() : new writer.Workbook();
    await addProtectionExamples(book);
    check(book);
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    const parts = unzipSync(bytes);
    const xml = (i) => strFromU8(parts['xl/worksheets/sheet' + i + '.xml']);
    assert.match(xml(1), /<sheetProtection /);
    assert.doesNotMatch(xml(3), /<sheetProtection/);
    assert.doesNotMatch(xml(4), /spinCount|saltValue|hashValue/);
    for (const reader of libraries) {
      const copy = await new reader.Workbook().xlsx.load(bytes);
      check(copy);
      const protectedSheet = copy.getWorksheet('Permissions');
      protectedSheet.unprotect();
      assert.equal(protectedSheet.sheetProtection, null);
      const saved = unzipSync(await copy.xlsx.writeBuffer());
      assert.doesNotMatch(strFromU8(saved['xl/worksheets/sheet1.xml']), /<sheetProtection/);
    }
  }
}
console.log(
  'Verified both sheet protection blocks, fifteen permission flags and removal in eight transfers',
);
