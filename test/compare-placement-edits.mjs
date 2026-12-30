// Compare live image hyperlinks and one-cell extents across XLSX transfers.
// Usage: node test/compare-placement-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { png } from './image-examples.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push((await import('@thegu/excelts')).default);

function addPicture(book) {
  const sheet = book.addWorksheet('Placement');
  const id = book.addImage({ buffer: png, extension: 'png' });
  const extent = { width: 40, height: 60 };
  const hyperlinks = { hyperlink: 'https://example.com/initial', tooltip: 'initial tip' };
  sheet.addImage(id, {
    tl: { col: 1, row: 2 },
    ext: extent,
    editAs: 'oneCell',
    hyperlinks,
  });
  return { sheet, extent, hyperlinks };
}

function change(image, target) {
  image.range.ext.width = 75;
  image.range.ext.height = 95;
  image.range.hyperlinks.hyperlink = target;
  image.range.hyperlinks.tooltip = 'edited tip';
}

function placement(image) {
  return {
    tl: [image.range.tl.nativeCol, image.range.tl.nativeRow],
    ext: { width: image.range.ext.width, height: image.range.ext.height },
    hyperlinks: { ...image.range.hyperlinks },
    editAs: image.range.editAs,
  };
}

const expected = {
  tl: [1, 2],
  ext: { width: 75, height: 95 },
  hyperlinks: { hyperlink: 'https://example.com/edited', tooltip: 'edited tip' },
  editAs: 'oneCell',
};
let transfers = 0;
let secondSaves = 0;
for (const Writer of libraries) {
  // ExcelJS streaming worksheets lack drawing methods.
  for (const streaming of Writer === ExcelJS ? [false] : [false, true]) {
    const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
    const { sheet, extent, hyperlinks } = addPicture(book);
    const image = sheet.getImages()[0];
    assert.equal(image.range.ext, extent, 'one-cell extent retains object identity');
    assert.equal(image.range.hyperlinks, hyperlinks, 'hyperlinks retain object identity');
    change(image, 'https://example.com/edited');
    assert.deepEqual(placement(image), expected);
    sheet.addRow(['placement']);
    if (streaming) {
      sheet.commit();
      await book.commit();
    }
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const loadedImage = loaded.getWorksheet('Placement').getImages()[0];
      assert.deepEqual(placement(loadedImage), expected);
      transfers++;
      loadedImage.range.ext.width = 123;
      loadedImage.range.ext.height = 45;
      loadedImage.range.hyperlinks.hyperlink = 'https://example.com/after-load';
      loadedImage.range.hyperlinks.tooltip = 'New tip';
      const second = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        const saved = await new Next.Workbook().xlsx.load(second);
        assert.deepEqual(placement(saved.getWorksheet('Placement').getImages()[0]), {
          ...expected,
          ext: { width: 123, height: 45 },
          hyperlinks: { hyperlink: 'https://example.com/after-load', tooltip: 'New tip' },
        });
        secondSaves++;
      }
    }
  }
}
console.log(`Verified ${transfers} placement transfers and ${secondSaves} second saves`);
