import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const calibri = { name: 'Calibri', size: 11 };
const part = 'xl/styles.xml';
const stylesOf = (bytes) => strFromU8(unzipSync(bytes)[part]);
const fontsOf = (bytes) => stylesOf(bytes).match(/<font>.*?<\/font>/gs);

/** A workbook with a plain and a formatted cell whose file starts with the given font. */
async function withFirstFont(font) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').value = 1;
  sheet.getCell('B1').value = 2;
  sheet.getCell('B1').font = { name: 'Georgia', size: 14 };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[part]);
  const changed = xml.replace(/(<fonts[^>]*>)<font>.*?<\/font>/s, `$1${font}`);
  assert.notEqual(changed, xml);
  files[part] = strToU8(changed);
  return zipSync(files);
}
const arial =
  '<font><sz val="10"/><color theme="1"/><name val="Arial"/><family val="2"/><charset val="204"/></font>';
const loadedArial = { name: 'Arial', size: 10, color: { theme: 1 }, family: 2, charset: 204 };

test('the default font of a loaded workbook survives saves and copies', async () => {
  const book = await new Workbook().xlsx.load(await withFirstFont(arial));
  assert.deepEqual(book.defaultFont, loadedArial);
  assert.equal(book.getWorksheet().getCell('A1').font, undefined);
  const saved = await book.xlsx.writeBuffer();
  const [first, second, ...rest] = fontsOf(saved);
  assert.match(first, /<name val="Arial"\/>.*<charset val="204"\/>.*<sz val="10"\/>/);
  assert.match(second, /Georgia/);
  assert.deepEqual(rest, []);
  assert.match(stylesOf(saved), /<cellStyleXfs count="1"><xf numFmtId="0" fontId="0"/);
  const copy = new Workbook();
  copy.model = book.model;
  const clone = new Workbook();
  clone.model = structuredClone(book.model);
  for (const other of [await new Workbook().xlsx.load(saved), copy, clone]) {
    assert.deepEqual(other.defaultFont, loadedArial);
    assert.equal(stylesOf(await other.xlsx.writeBuffer()), stylesOf(saved));
  }
  // The setting does not depend on the format of any cell.
  assert.equal(fontsOf(await book.xlsx.writeBuffer({ useStyles: false }))[0], first);
});

test('a file without fonts takes the default of a new workbook', async () => {
  const files = unzipSync(await withFirstFont(arial));
  delete files[part];
  files['xl/_rels/workbook.xml.rels'] = strToU8(
    strFromU8(files['xl/_rels/workbook.xml.rels']).replace(
      /<Relationship [^>]*\/styles"[^>]*>/,
      '',
    ),
  );
  files['xl/worksheets/sheet1.xml'] = strToU8(
    strFromU8(files['xl/worksheets/sheet1.xml']).replace(/ s="\d+"/g, ''),
  );
  const book = new Workbook();
  book.defaultFont = { name: 'Arial', size: 8 };
  await book.xlsx.load(zipSync(files));
  assert.deepEqual(book.defaultFont, calibri);
});

test('defaultFont chooses the font of cells without their own in a new workbook', async () => {
  const book = new Workbook();
  assert.deepEqual(book.defaultFont, calibri);
  assert.equal(book.model.defaultFont, undefined);
  const source = { name: 'Arial', size: 9, color: { argb: 'FF123456' } };
  book.defaultFont = source;
  source.name = 'Later';
  assert.equal(book.defaultFont.name, 'Arial');
  assert.ok(Object.isFrozen(book.defaultFont));
  const sheet = book.addWorksheet('Data');
  sheet.addRow(['plain', 'bold', 'same']);
  sheet.getCell('B1').font = { ...book.defaultFont, bold: true };
  sheet.getCell('C1').font = book.defaultFont;
  const bytes = await book.xlsx.writeBuffer();
  assert.equal(fontsOf(bytes).length, 2);
  const cells = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.doesNotMatch(cells, /<c r="[AC]1" s=/);
  assert.deepEqual((await new Workbook().xlsx.load(bytes)).defaultFont, book.defaultFont);
});

test('an omitted name or size is that of Calibri 11, and an unset default font too', () => {
  const book = new Workbook();
  book.defaultFont = { size: 9 };
  assert.deepEqual(book.defaultFont, { name: 'Calibri', size: 9 });
  book.defaultFont = { name: 'Arial', size: null, bold: true };
  assert.deepEqual(book.defaultFont, { name: 'Arial', size: 11, bold: true });
  for (const wrong of [{ size: -1 }, { name: 5 }, { family: 99 }, 'Arial', 9])
    assert.throws(() => (book.defaultFont = wrong), /style|font/i);
  assert.throws(() => (book.model = { ...book.model, defaultFont: { size: 900 } }), RangeError);
  assert.equal(book.defaultFont.name, 'Arial');
  for (const nothing of [undefined, null]) {
    book.defaultFont = { name: 'Arial' };
    book.defaultFont = nothing;
    assert.deepEqual(book.defaultFont, calibri);
  }
});

async function streamed(options, prepare, finish = () => {}) {
  const writer = new stream.xlsx.WorkbookWriter(options);
  prepare(writer);
  const sheet = writer.addWorksheet('Data');
  const row = sheet.addRow([1, 2]);
  row.getCell(2).font = calibri;
  row.commit();
  sheet.commit();
  finish(writer);
  await writer.commit();
  return writer.stream.read();
}

test('the streaming writer takes a default font until the workbook is committed', async () => {
  const choose = (writer) => (writer.defaultFont = { name: 'Arial', size: 9 });
  for (const options of [{ useStyles: true }, {}])
    for (const steps of [[choose], [() => {}, choose]]) {
      const bytes = await streamed(options, ...steps);
      assert.match(fontsOf(bytes)[0], /<name val="Arial"\/><sz val="9"\/>/);
      const book = await new Workbook().xlsx.load(bytes);
      assert.deepEqual(book.defaultFont, { name: 'Arial', size: 9 });
      // An explicit font never turns into a default that was chosen later.
      if (options.useStyles) assert.deepEqual(book.getWorksheet().getCell('B1').font, calibri);
    }
  const loaded = await new Workbook().xlsx.load(await withFirstFont(arial));
  loaded.removeWorksheet('Data');
  const bytes = await streamed({}, (writer) => (writer.model = loaded.model));
  assert.deepEqual((await new Workbook().xlsx.load(bytes)).defaultFont, loadedArial);
});

test('the streaming reader reports the default font when it caches styles', async () => {
  const bytes = await withFirstFont(arial);
  for (const [styles, expected] of [
    ['cache', loadedArial],
    ['ignore', calibri],
  ]) {
    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles });
    for await (const sheet of reader) for await (const row of sheet) assert.equal(row.number, 1);
    assert.deepEqual(reader.defaultFont, expected);
  }
});
