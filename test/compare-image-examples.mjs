import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { unzipSync } from 'fflate';
import * as ExcelTS from '@thegu/excelts';
import { jpeg, png, url, addImageExamples } from './image-examples.mjs';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const target = 'https://example.org/report';
class ReportLink {
  get hyperlink() {
    return target;
  }
  get tooltip() {
    return 'Report';
  }
}
function point(anchor) {
  return anchor && [anchor.nativeCol, anchor.nativeRow, anchor.nativeColOff, anchor.nativeRowOff];
}
// Known difference: ExcelJS offsets are width * 10000 in a 640000 by 180000
// default cell. ExcelTS offsets are EMU, 609600 by 190500.
const offsets = new Map([
  [ExcelJS, { half: [320000, 90000], tl: [72000, 72000], br: [64670, 71999] }],
  [ExcelTS, { half: [304800, 95250], tl: [68580, 76200], br: [61598, 76200] }],
]);
function checkPositions(sheet, writer, unwrittenExcelJS = false) {
  const { half, tl, br } = offsets.get(writer);
  const pictures = sheet.getImages();
  assert.deepEqual(
    pictures.map(({ range }) => point(range.tl)),
    [
      [1, 1, 0, 0],
      [1, 1, ...half],
      [0, 0, ...tl],
      [0, 0, 0, 0],
      [0, 0, 0, 0],
      [0, 0, 0, 0],
    ],
  );
  assert.deepEqual(
    pictures.map(({ range }) => point(range.br)),
    [[4, 6, 0, 0], [3, 5, ...half], [2, 3, ...br], undefined, undefined, undefined],
  );
  const fixed = { width: 500, height: 200 };
  assert.deepEqual(
    pictures.map(({ range }) => range.ext),
    [undefined, undefined, undefined, fixed, fixed, { width: 1, height: 1 }],
  );
  for (const [index, { range }] of pictures.entries()) {
    assert.equal(range.editAs, unwrittenExcelJS && ![0, 2].includes(index) ? undefined : 'oneCell');
    assert.equal(
      range.hyperlinks?.hyperlink,
      [undefined, undefined, undefined, undefined, url, target][index],
    );
    assert.equal(
      range.hyperlinks?.tooltip,
      [undefined, undefined, undefined, undefined, url, 'Report'][index],
    );
  }
}
function checkCopy(book, writer) {
  const sheet = book.getWorksheet('Pictures');
  checkPositions(sheet, writer);
  // ExcelJS numbers images in package encounter order. Resolve each relationship
  // through the loaded workbook, since its IDs can differ from the original IDs.
  const background = sheet.getBackgroundImageId();
  assert.equal(typeof background, 'number');
  assert.deepEqual(Buffer.from(book.getImage(background).buffer), jpeg);
  const ids = sheet.getImages().map(({ imageId }) => imageId);
  const [bytes, , data] = ids;
  assert.deepEqual(ids, [bytes, bytes, data, data, data, bytes]);
  assert.equal(new Set([background, bytes, data]).size, 3);
  for (const id of [bytes, data]) {
    assert.equal(typeof id, 'number');
    assert.deepEqual(Buffer.from(book.getImage(id).buffer), png);
  }
}
const dir = await mkdtemp(join(tmpdir(), 'excelts-pictures-'));
try {
  const filename = join(dir, 'background.jpg');
  await writeFile(filename, jpeg);
  for (const [lib, streaming] of [
    [ExcelJS, false],
    [ExcelTS, false],
    [ExcelTS, true],
  ]) {
    const book = streaming ? new lib.stream.xlsx.WorkbookWriter() : new lib.Workbook();
    const sheet = addImageExamples(book, filename);
    sheet.addImage(1, {
      tl: { col: 0, row: 0 },
      ext: { width: 1, height: 1 },
      hyperlinks: new ReportLink(),
    });
    assert.equal(sheet.getBackgroundImageId(), 0);
    assert.deepEqual(
      sheet.getImages().map((p) => p.imageId),
      [1, 1, 2, 2, 2, 1],
    );
    checkPositions(sheet, lib, lib === ExcelJS);
    if (streaming) await book.commit();
    const buffer = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    const parts = unzipSync(buffer);
    const start = streaming ? 0 : 1;
    for (const [path, expected] of [
      ['image' + start + '.jpeg', jpeg],
      ['image' + (start + 1) + '.png', png],
      ['image' + (start + 2) + '.png', png],
    ])
      assert.deepEqual(Buffer.from(parts['xl/media/' + path]), expected);
    for (const reader of [ExcelJS, ExcelTS]) {
      checkCopy(await new reader.Workbook().xlsx.load(buffer), lib);
    }
  }
} finally {
  await rm(dir, { recursive: true, force: true });
}
console.log(
  'Verified seven image examples, native offsets and getter-based links in six transfers',
);
