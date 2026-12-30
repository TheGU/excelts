// Compare workbook media lookup, imported metadata and image links.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from '@thegu/excelts';
import { jpeg, png } from './image-examples.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, ExcelTS];

function bytes(entry) {
  return Buffer.from(entry.buffer);
}

function checkImported(book) {
  assert.equal(book.media.length, 2);
  assert.deepEqual(
    book.media.map(({ name, extension, index }) => [name, extension, index]),
    [
      ['image1', 'jpeg', 0],
      ['image2', 'png', 1],
    ],
  );
  assert.deepEqual(
    book.model.media.map(({ name, extension, index }) => [name, extension, index]),
    [
      ['image1', 'jpeg', 0],
      ['image2', 'png', 1],
    ],
  );
  for (const [id, expected] of [
    [0, jpeg],
    [1, png],
  ]) {
    assert.deepEqual(bytes(book.getImage(id)), expected);
    assert.deepEqual(bytes(book.model.media[id]), expected);
  }
  const sheet = book.getWorksheet('Pictures');
  assert.equal(sheet.getBackgroundImageId(), 0);
  assert.deepEqual(
    sheet.getImages().map((image) => image.imageId),
    [1],
  );
}

function author(Writer) {
  const book = new Writer.Workbook();
  const jpgId = book.addImage({ buffer: jpeg, extension: 'jpeg' });
  const pngId = book.addImage({ buffer: png, extension: 'png' });
  assert.deepEqual([jpgId, pngId], [0, 1]);
  assert.deepEqual(
    book.media.map(({ extension }) => extension),
    ['jpeg', 'png'],
  );
  assert.deepEqual(
    book.model.media.map(({ extension }) => extension),
    ['jpeg', 'png'],
  );
  const sheet = book.addWorksheet('Pictures');
  sheet.addBackgroundImage(jpgId);
  sheet.addImage(pngId, 'B2:D6');
  return book;
}

for (const Writer of libraries) {
  const draft = author(Writer);
  const model = draft.model;
  draft.xlsx.prepareModel(model, {});
  assert.deepEqual(
    model.media.map((m) => m.name),
    ['image1', 'image2'],
  );
  const authored = author(Writer);
  assert.equal(authored.getImage(0).name, undefined);
  const data = await authored.xlsx.writeBuffer();
  assert.deepEqual(
    authored.media.map((m) => m.name),
    ['image1', 'image2'],
  );
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(data);
    checkImported(loaded);
  }
}

// ExcelJS streaming supports media registration but its streaming worksheet
// supports backgrounds only. ExcelTS also supports placed images.
for (const Writer of libraries) {
  const book = new Writer.stream.xlsx.WorkbookWriter();
  const id = book.addImage({ buffer: png, extension: 'png' });
  assert.equal(id, 0);
  assert.deepEqual(
    book.media.map(({ name, extension }) => [name, extension]),
    [['image0.png', 'png']],
  );
  const sheet = book.addWorksheet('Pictures');
  assert.equal(book.getImage(id).name, 'image0.png');
  sheet.addBackgroundImage(id);
  if (Writer === ExcelTS) {
    sheet.addImage(id, 'A1:B2');
  }
  sheet.commit();
  await book.commit();
  const data = book.stream.read();
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(data);
    assert.deepEqual(bytes(loaded.getImage(0)), png);
    assert.equal(loaded.getImage(0).extension, 'png');
    assert.equal(loaded.media[0].name, 'image0');
    assert.equal(loaded.media[0].index, 0);
    assert.equal(loaded.getWorksheet('Pictures').getBackgroundImageId(), 0);
    if (Writer === ExcelTS) {
      assert.deepEqual(
        loaded
          .getWorksheet('Pictures')
          .getImages()
          .map((image) => image.imageId),
        [0],
      );
    }
  }
}
console.log(
  `Verified document and streaming media lookup across ${libraries.length ** 2} document and ${libraries.length ** 2} stream transfers`,
);
