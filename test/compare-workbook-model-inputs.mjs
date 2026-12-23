// Compare whole-workbook model inputs, including live sheets and theme arrays.
// Usage: node test/compare-workbook-model-inputs.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync } from 'fflate';
import { png } from './image-examples.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

function source(Library) {
  const book = new Library.Workbook();
  book.addWorksheet('Cover');
  const report = book.addWorksheet('Report', { state: 'veryHidden' });
  report.getCell('B2').value = 12;
  report.autoFilter = 'A1:B7';
  book.definedNames.add('Report!$B$2', 'Total');
  const id = book.addImage({ buffer: png, extension: 'png' });
  report.addImage(id, 'D2:E4');
  return book;
}

function check(book, label) {
  assert.deepEqual(
    book.worksheets.map((sheet) => sheet.name),
    ['Cover', 'Report'],
    label,
  );
  assert.equal(book.getWorksheet('Report').getCell('B2').value, 12, label);
  assert.equal(book.getWorksheet('Report').autoFilter, 'A1:B7', label);
  assert.equal(book.getWorksheet('Report').getImages().length, 1, label);
  assert.equal(book.getWorksheet('Report').state, 'veryHidden', label);
  assert.equal(book.getWorksheet('Report').getCell('B2').name, 'Total', label);
}

const original = source(ExcelJS);
const archive = unzipSync(new Uint8Array(await original.xlsx.writeBuffer()));
const themePath = Object.keys(archive).find((path) => /^xl\/theme\/theme\d+\.xml$/.test(path));
assert.ok(themePath, 'source archive contains a theme');
const themeXML = new TextDecoder().decode(archive[themePath]);
let assignments = 0;
let transfers = 0;
for (const [sourceName, Source] of libraries) {
  const sourceBook = source(Source);
  const snapshot = structuredClone(sourceBook.model);
  const firstSave = await sourceBook.xlsx.writeBuffer();
  const written = structuredClone(sourceBook.model);
  const reloaded = (await new Source.Workbook().xlsx.load(firstSave)).model;
  for (const [destinationName, Destination] of libraries) {
    for (const [kind, input] of [
      ['snapshot', structuredClone(snapshot)],
      ['written', structuredClone(written)],
      ['reloaded', structuredClone(reloaded)],
      ['live worksheets', { ...structuredClone(snapshot), worksheets: sourceBook.worksheets }],
      ['empty theme list', { ...structuredClone(snapshot), themes: [] }],
      ['theme XML list', { ...structuredClone(snapshot), themes: [themeXML] }],
    ]) {
      const target = new Destination.Workbook();
      const label = `${sourceName} -> ${destinationName} (${kind})`;
      if (kind === 'live worksheets' && destinationName === 'ExcelJS') {
        assert.throws(
          () => {
            target.model = input;
          },
          undefined,
          label,
        );
        continue;
      }
      target.model = input;
      check(target, label);
      assignments++;
      const bytes = await target.xlsx.writeBuffer();
      const files = unzipSync(new Uint8Array(bytes));
      const actualTheme = Object.keys(files).filter((path) =>
        /^xl\/theme\/(?:theme\d+|0)\.xml$/.test(path),
      );
      if (kind.includes('theme')) {
        assert.match(
          new TextDecoder().decode(files['xl/_rels/workbook.xml.rels']),
          /Target="theme\/theme1\.xml"/,
        );
        if (destinationName === 'ExcelTS') assert.deepEqual(actualTheme, ['xl/theme/theme1.xml']);
      }
      if (kind === 'empty theme list' && destinationName === 'ExcelJS')
        assert.deepEqual(actualTheme, []);

      if (kind === 'theme XML list' && destinationName === 'ExcelJS') {
        assert.deepEqual(actualTheme, ['xl/theme/0.xml']);
      }
      for (const [readerName, Reader] of libraries) {
        if (destinationName === 'ExcelJS' && kind.includes('theme') && readerName === 'ExcelTS') {
          await assert.rejects(
            () => new Reader.Workbook().xlsx.load(bytes),
            (error) => error?.code === 'PACKAGE',
            `${label} -> ${readerName}: upstream theme relationship is malformed`,
          );
          continue;
        }
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        check(loaded, `${label} -> ${readerName}`);
        transfers++;
      }
    }
  }
}
console.log(`Verified ${assignments} workbook model assignments and ${transfers} XLSX transfers`);
