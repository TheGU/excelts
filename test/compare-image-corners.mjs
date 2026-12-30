// Compare normalized reversed image corners in document and streaming XLSX.
// Usage: node test/compare-image-corners.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { png } from './image-examples.mjs';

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

const placements = [
  ['D6:B3', [1, 2, 0, 0], [4, 6, 0, 0]],
  ['B6:D3', [1, 2, 0, 0], [4, 6, 0, 0]],
  ['$D$6:$B$3', [1, 2, 0, 0], [4, 6, 0, 0]],
  ['D3:B6', [1, 2, 0, 0], [4, 6, 0, 0], true],
  ['XFD1048576:A1', [0, 0, 0, 0], [16384, 1048576, 0, 0]],
];
function point(anchor) {
  return anchor && [anchor.nativeCol, anchor.nativeRow, anchor.nativeColOff, anchor.nativeRowOff];
}
function verify(sheet, label) {
  const images = sheet.getImages();
  assert.equal(images.length, placements.length, label);
  images.forEach(({ range }, i) => {
    assert.equal(range.editAs, 'oneCell', label);
    assert.deepEqual(point(range.tl), placements[i][1], `${label}: ${placements[i][0]} top-left`);
    assert.deepEqual(
      point(range.br),
      placements[i][2],
      `${label}: ${placements[i][0]} bottom-right`,
    );
  });
}
async function write(Library, streaming, label) {
  const book = streaming ? new Library.stream.xlsx.WorkbookWriter() : new Library.Workbook();
  const sheet = book.addWorksheet('Corners');
  const id = book.addImage({ buffer: png, extension: 'png' });
  for (const [address, , , replace] of placements) {
    sheet.addImage(id, replace ? 'A1:A2' : address);
    if (replace) {
      const image = sheet.getImages().at(-1);
      image.model = { ...image.model, range: address };
    }
  }
  verify(sheet, label);
  if (streaming) {
    await book.commit();
    return book.stream.read();
  }
  return book.xlsx.writeBuffer();
}

let firstReads = 0;
let secondReads = 0;
for (const [name, Writer] of libraries) {
  for (const streaming of Writer === ExcelJS ? [false] : [false, true]) {
    const label = name + (streaming ? ' stream' : ' document');
    const bytes = await write(Writer, streaming, label);
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      verify(loaded.getWorksheet('Corners'), `${label} -> ${readerName}`);
      firstReads++;
      const second = await loaded.xlsx.writeBuffer();
      for (const [nextName, Next] of libraries) {
        const again = await new Next.Workbook().xlsx.load(second);
        verify(again.getWorksheet('Corners'), `${label} -> ${readerName} -> ${nextName}`);
        secondReads++;
      }
    }
  }
}
console.log(
  `Verified picture corners across ${firstReads} transfers and ${secondReads} second reads`,
);
