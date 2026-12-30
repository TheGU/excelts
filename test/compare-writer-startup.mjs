import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const configurations = [
  undefined,
  {},
  { comment: 'startup', forceLocalTime: true, forceZip64: true, store: true },
  { zlib: { level: 0 } },
  { zlib: { level: 0 }, forceZip64: true },
  { zlib: { level: 3 } },
  { zlib: { level: 9 } },
];

let referenceTheme;
async function verify(Writer, Readers, options) {
  const zipOptions = options ?? {};
  const writerOptions = options === undefined ? {} : { zip: structuredClone(options) };
  const book = new Writer.stream.xlsx.WorkbookWriter(writerOptions);
  if (options === undefined) assert.equal(book.zipOptions, undefined);
  const ready = book.promise;
  assert.equal(book.promise, ready);
  const startup = await ready;
  assert.equal(book.promise, ready);
  assert.deepEqual(startup, [undefined, undefined]);
  if (options !== undefined) {
    const settings = book.zipOptions;
    assert.equal(settings?.comment, zipOptions.comment ?? '');
    assert.equal(settings?.forceLocalTime, zipOptions.forceLocalTime ?? false);
    assert.equal(settings?.forceZip64, zipOptions.forceZip64 ?? false);
    assert.equal(
      settings?.store,
      zipOptions.store ?? (zipOptions.zlib?.level === 0 && !zipOptions.forceZip64),
    );
    assert.equal(settings.zlib.level, zipOptions.zlib?.level ?? 1);
  }
  const first = book.addWorksheet('First');
  first.addRow(['startup', 42]).commit();
  first.commit();
  const second = book.addWorksheet('Second');
  second.addRow(['later sheet']).commit();
  second.commit();
  await book.commit();
  assert.equal(book.promise, ready);
  const data = book.stream.read();
  const forceZip64 = zipOptions.forceZip64 ?? false;
  const commentLength = Buffer.byteLength(zipOptions.comment ?? '');
  const end = data.length - 22 - commentLength;
  assert.equal(data.readUInt32LE(end - 20) === 0x07064b50, forceZip64);
  const store = zipOptions.store ?? (zipOptions.zlib?.level === 0 && !forceZip64);
  let offset = forceZip64
    ? Number(data.readBigUInt64LE(Number(data.readBigUInt64LE(end - 12)) + 48))
    : data.readUInt32LE(end + 16);
  const footer = forceZip64 ? Number(data.readBigUInt64LE(end - 12)) : end;
  while (offset < footer) {
    assert.equal(data.readUInt16LE(offset + 10), store ? 0 : 8);
    offset +=
      46 +
      data.readUInt16LE(offset + 28) +
      data.readUInt16LE(offset + 30) +
      data.readUInt16LE(offset + 32);
  }
  assert.equal(offset, footer);
  const files = unzipSync(data);
  const xml = (path) => strFromU8(files[path]);
  assert.match(xml('_rels/.rels'), /Target="xl\/workbook.xml"/);
  assert.ok(files['xl/theme/theme1.xml']);
  const theme = xml('xl/theme/theme1.xml');
  // Compare the whole Office theme, ignoring only whitespace between XML tags.
  const normalized = theme.trim().replace(/>\s+</g, '><');
  if (Writer === ExcelJS) referenceTheme = normalized;
  else assert.equal(normalized, referenceTheme);
  for (const value of ['4F81BD', 'EEECE1', 'C0504D', 'Calibri', 'Cambria'])
    assert.ok(theme.includes(value), `theme contains ${value}`);
  assert.match(xml('xl/workbook.xml'), /name="First"/);
  assert.match(xml('xl/workbook.xml'), /name="Second"/);
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(data);
    assert.equal(copy.getWorksheet('First').getCell('A1').value, 'startup');
    assert.equal(copy.getWorksheet('First').getCell('B1').value, 42);
    assert.equal(copy.getWorksheet('Second').getCell('A1').value, 'later sheet');
  }
}

for (const Writer of libraries)
  for (const options of configurations) await verify(Writer, libraries, options);
console.log(
  `Verified writer startup, ZIP settings, theme and ${configurations.length * libraries.length ** 2} writer-reader transfers`,
);
