// Compare editable workbook media registrations and bytes across XLSX transfers.
// Usage: node test/compare-media-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { png, jpeg } from './image-examples.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push((await import('@thegu/excelts')).default);

const original = Buffer.from(png);
const replacement = Buffer.from(jpeg);

function register(book) {
  const supplied = { buffer: original, extension: 'png' };
  const id = book.addImage(supplied);
  assert.equal(id, 0);
  const entry = book.getImage(id);
  assert.equal(book.media, book.media, 'stable registration list');
  assert.equal(entry, book.media[id], 'lookup and media registration share identity');
  assert.notEqual(entry, supplied, 'registration copies the outer input');
  assert.equal(entry.buffer, original, 'registration retains buffer identity');
  assert.equal(entry.extension, 'png');
  assert.deepEqual(bytes(entry), original, 'registration retains the original bytes');
  return { entry };
}

function editObject(entry) {
  entry.extension = 'jpeg';
  entry.buffer = replacement;
  entry.name = 'image1.jpeg';
}

function bytes(entry) {
  return Buffer.from(entry.buffer ?? Buffer.from(entry.base64.split(',').at(-1), 'base64'));
}

function assertMedia(book, expected) {
  assert.equal(book.media.length, 1);
  assert.equal(book.getImage(0), book.media[0]);
  assert.equal(book.media[0].extension, expected.extension);
  assert.deepEqual(bytes(book.media[0]), expected.bytes);
}

// Raw ArrayBuffers also stay live, including when edited via another view.
for (const Lib of libraries) {
  const book = new Lib.Workbook();
  book.addWorksheet('ArrayBuffer');
  const view = new Uint8Array(original.length);
  const id = book.addImage({ extension: 'png', buffer: view.buffer });
  assert.equal(book.getImage(id).buffer, view.buffer);
  view.set(original);
  const saved = await new Lib.Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(bytes(saved.getImage(id)), original);
}

// A committed background relationship does not follow later edits to the sheet.
for (const Writer of libraries) {
  const book = new Writer.stream.xlsx.WorkbookWriter();
  const first = book.addImage({ buffer: original, extension: 'png' });
  const next = book.addImage({ buffer: replacement, extension: 'jpeg' });
  const sheet = book.addWorksheet('Selected');
  const empty = book.addWorksheet('Empty');
  sheet.addBackgroundImage(first);
  sheet.commit();
  empty.commit();
  sheet.addBackgroundImage(next);
  empty.addBackgroundImage(first);
  assert.equal(sheet.getBackgroundImageId(), next);
  await book.commit();
  const data = book.stream.read();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(data);
    const id = copy.getWorksheet('Selected').getBackgroundImageId();
    assert.deepEqual(bytes(copy.getImage(id)), original);
    assert.equal(copy.getWorksheet('Empty').getBackgroundImageId(), undefined);
  }
}

let transfers = 0;
let secondSaves = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
    const { entry } = register(book);
    const sheet = book.addWorksheet('Media');
    if (!streaming || Writer !== ExcelJS) sheet.addImage(0, 'A1:B2');
    editObject(entry);
    assert.equal(book.getImage(0), entry);
    assert.deepEqual(bytes(entry), replacement);
    if (streaming) {
      sheet.addRow(['media']);
      sheet.commit();
      await book.commit();
    }
    const data = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    assertMedia(book, { extension: 'jpeg', bytes: replacement });
    assert.equal(book.getImage(0), entry);
    if (!streaming) assert.equal(entry.name, 'image1');
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(data);
      assertMedia(loaded, { extension: 'jpeg', bytes: replacement });
      transfers++;
      const loadedEntry = loaded.getImage(0);
      loadedEntry.extension = 'png';
      loadedEntry.base64 = `data:image/png;base64,${original.toString('base64')}`;
      loadedEntry.name = 'image1.png';
      delete loadedEntry.buffer;
      assertMedia(loaded, { extension: 'png', bytes: original });
      const second = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        const saved = await new Next.Workbook().xlsx.load(second);
        assertMedia(saved, { extension: 'png', bytes: original });
        secondSaves++;
      }
    }
  }
}
console.log(`Verified ${transfers} media transfers and ${secondSaves} second saves`);
