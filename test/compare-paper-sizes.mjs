// ExcelJS 4.4.0 README, Page Setup paper size choices.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const prefix = process.argv.slice(2).find((arg) => arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const choices = [
  ['Letter', undefined],
  ['Legal', 5],
  ['Executive', 7],
  ['A3', 8],
  ['A4', 9],
  ['A5', 11],
  ['B5JIS', 13],
  ['Envelope10', 20],
  ['EnvelopeDL', 27],
  ['EnvelopeC5', 28],
  ['EnvelopeB5', 34],
  ['EnvelopeMonarch', 37],
  ['JapanPostcardRotated', 82],
  ['16K', 119],
];

function check(sheet, expected) {
  assert.deepEqual(sheet.pageSetup.paperSize, expected, `${sheet.name} paperSize`);
}

for (const writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new writer.stream.xlsx.WorkbookWriter() : new writer.Workbook();
    for (const [name, paperSize] of choices) {
      const sheet = book.addWorksheet(name, {
        pageSetup: paperSize === undefined ? {} : { paperSize },
      });
      check(sheet, paperSize);
      if (streaming) sheet.addRow([name]).commit();
      else sheet.addRow([name]);
    }
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    const archive = unzipSync(bytes);
    for (const [index, [name, paperSize]] of choices.entries()) {
      const xml = strFromU8(archive[`xl/worksheets/sheet${index + 1}.xml`]);
      const attribute = xml.match(/<pageSetup\b[^>]*\bpaperSize="([^"]*)"/);
      assert.equal(
        attribute?.[1],
        paperSize === undefined ? undefined : String(paperSize),
        `${name} XML`,
      );
    }
    for (const reader of libraries) {
      const copy = await new reader.Workbook().xlsx.load(bytes);
      for (const [name, paperSize] of choices) check(copy.getWorksheet(name), paperSize);
    }
  }
}

console.log(
  `Checked ${choices.length} paper sizes through ${2 * libraries.length ** 2} document and streaming transfers`,
);
