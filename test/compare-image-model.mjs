// Compare image placement models, anchor scales and ownership across XLSX transfers.
// Usage: node test/compare-image-model.mjs /tmp/excelts-reference [--reference]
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

const link = { hyperlink: 'https://example.com/image', tooltip: 'image tip' };
// Known difference: ExcelJS offsets are width * 10000 and a default cell is
// 640000 by 180000. ExcelTS offsets are EMU, 609600 by 190500.
const units = new Map(
  libraries.map((library) => [
    library,
    library === ExcelJS
      ? { sizes: [200000, 300000, 640000, 180000], tl: [50000, 150000], br: [320000, 45000] }
      : { sizes: [1333500, 381000, 609600, 190500], tl: [333375, 190500], br: [304800, 47625] },
  ]),
);
function check(sheet, fixed, writer, reader) {
  const [picture] = sheet.getImages();
  assert.equal(picture.worksheet, sheet);
  const { tl, br, ext } = picture.range;
  assert.equal(tl.worksheet, sheet);
  const model = picture.model;
  assert.equal(model.type, 'image');
  assert.equal(model.imageId, 0);
  assert.deepEqual(model.range.tl, tl.model);
  if (fixed) {
    assert.deepEqual(model.range.tl, {
      nativeCol: 2,
      nativeRow: 3,
      nativeColOff: 0,
      nativeRowOff: 0,
    });
    assert.equal(br, undefined);
    assert.deepEqual(ext, { width: 40, height: 60 });
    assert.deepEqual(model.range.ext, ext);
    assert.equal(model.hyperlinks.hyperlink, link.hyperlink);
    assert.equal(model.hyperlinks.tooltip, link.tooltip);
  } else {
    assert.deepEqual(
      [tl.colWidth, tl.rowHeight, br.colWidth, br.rowHeight],
      units.get(reader).sizes,
    );
    const offsets = units.get(writer);
    assert.deepEqual(model.range.tl, {
      nativeCol: 1,
      nativeRow: 2,
      nativeColOff: offsets.tl[0],
      nativeRowOff: offsets.tl[1],
    });
    assert.deepEqual(model.range.br, {
      nativeCol: 3,
      nativeRow: 4,
      nativeColOff: offsets.br[0],
      nativeRowOff: offsets.br[1],
    });
    assert.equal(model.range.editAs, 'oneCell');
    assert.equal(ext, undefined);
  }
  model.range.tl.nativeCol = 9;
  assert.notEqual(tl.nativeCol, 9);
}
let transfers = 0;
for (const Writer of libraries) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Picture');
  const imageId = book.addImage({ buffer: png, extension: 'png' });
  sheet.addImage(imageId, 'A1:B2');
  const [picture] = sheet.getImages();
  sheet.getColumn(2).width = 20;
  sheet.getRow(3).height = 30;
  for (const fixed of [false, true]) {
    picture.model = fixed
      ? {
          type: 'image',
          imageId,
          range: { tl: { col: 2, row: 3 }, ext: { width: 40, height: 60 }, editAs: 'oneCell' },
          hyperlinks: link,
        }
      : {
          type: 'image',
          imageId,
          range: { tl: { col: 1.25, row: 2.5 }, br: { col: 3.5, row: 4.25 }, editAs: 'oneCell' },
        };
    check(sheet, fixed, Writer, Writer);
    const bytes = await book.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      check(loaded.getWorksheet('Picture'), fixed, Writer, Reader);
      transfers++;
    }
  }
}
console.log(`Checked image models and anchor scales through ${transfers} transfers`);
