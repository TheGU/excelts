// Compare shared image bytes across workbook model transfers.
// Usage: node test/compare-model-media.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];
const gif = Uint8Array.from(
  Buffer.from('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==', 'base64'),
);

const edited = gif.slice();
edited[13] = 77;
const expected = [edited, edited, gif];

const sources = {
  uint8array: () => gif.slice(),
  buffer: () => Buffer.from(gif),
  arraybuffer: () => gif.slice().buffer,
};

function pictureIds(book) {
  return book.worksheets.flatMap((sheet) => sheet.getImages().map((image) => image.imageId));
}

function imageBytes(book, ids) {
  return ids.map((id) => new Uint8Array(book.getImage(id).buffer));
}

let transfers = 0;
let reads = 0;
let saves = 0;
for (const [libraryName, Library] of libraries) {
  for (const [kind, makeBytes] of Object.entries(sources)) {
    const source = new Library.Workbook();
    const shared = makeBytes();
    const ids = [shared, shared, makeBytes()].map((buffer) =>
      source.addImage({ buffer, extension: 'gif' }),
    );
    const [one, two] = ['One', 'Two'].map((name) => source.addWorksheet(name));
    one.addImage(ids[0], 'A1:B2');
    two.addImage(ids[1], 'A1:B2');
    two.addImage(ids[2], 'D1:E2');
    const copy = new Library.Workbook();
    copy.model = structuredClone(source.model);
    const copiedIds = pictureIds(copy);
    assert.equal(copiedIds.length, 3, `${libraryName} ${kind}: placement imageIds`);
    const firstBuffer = copy.getImage(copiedIds[0]).buffer;
    if (firstBuffer instanceof ArrayBuffer) new Uint8Array(firstBuffer)[13] = 77;
    else firstBuffer[13] = 77;
    assert.deepEqual(
      imageBytes(copy, copiedIds),
      expected,
      `${libraryName} ${kind}: restored byte sharing`,
    );
    assert.deepEqual(
      imageBytes(source, ids),
      [gif, gif, gif],
      `${libraryName} ${kind}: source isolation`,
    );
    const bytes = await copy.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const loadedIds = pictureIds(loaded);
      assert.deepEqual(
        imageBytes(loaded, loadedIds),
        expected,
        `${libraryName} ${kind} -> ${readerName}`,
      );
      reads++;
      const secondBytes = await loaded.xlsx.writeBuffer();
      for (const [nextName, Next] of libraries) {
        const second = await new Next.Workbook().xlsx.load(secondBytes);
        assert.deepEqual(
          imageBytes(second, pictureIds(second)),
          expected,
          `${libraryName} ${kind} -> ${readerName} -> ${nextName} second save`,
        );
        saves++;
      }
    }
    transfers++;
  }
}
console.log(
  `Verified ${transfers} media model transfers, ${reads} XLSX transfers and ${saves} second saves.`,
);
