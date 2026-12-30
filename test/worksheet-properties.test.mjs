import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { PassThrough } from 'node:stream';

const path = 'xl/worksheets/sheet1.xml';

async function input(format) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Format');
  assert.equal(sheet.properties.dyDescent, 55);
  sheet.getCell('A1').value = 'retained';
  const entries = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(entries[path]);
  assert.match(xml, /<sheetFormatPr [^>]*\/>/);
  entries[path] = strToU8(xml.replace(/<sheetFormatPr [^>]*\/>/, format));
  return zipSync(entries);
}

test('an imported sheet format without font descent uses zero through a second save', async () => {
  const bytes = await input('<sheetFormatPr defaultRowHeight="16.5"/>');
  const book = await new Workbook().xlsx.load(bytes);
  assert.equal(book.getWorksheet().properties.defaultRowHeight, 16.5);
  assert.equal(book.getWorksheet().properties.dyDescent, 0);
  const saved = await book.xlsx.writeBuffer();
  assert.match(strFromU8(unzipSync(saved)[path]), /x14ac:dyDescent="0"/);
  const copy = await new Workbook().xlsx.load(saved);
  assert.equal(copy.getWorksheet().properties.dyDescent, 0);
  assert.equal(copy.getWorksheet().getCell('A1').value, 'retained');
});

test('absent or skipped worksheet formatting retains creation defaults', async () => {
  const missing = await new Workbook().xlsx.load(await input(''));
  const skipped = await new Workbook().xlsx.load(
    await input('<sheetFormatPr defaultRowHeight="16.5"/>'),
    { ignoreNodes: ['sheetFormatPr'] },
  );
  for (const book of [missing, skipped]) {
    const { defaultRowHeight, dyDescent } = book.getWorksheet().properties;
    assert.equal(defaultRowHeight, 15);
    assert.equal(dyDescent, 55);
  }
});

test('explicit font descent accepts fractions and ignores negative or nonnumeric input', async () => {
  for (const [value, expected] of [
    ['0.25', 0.25],
    ['-1', 0],
    ['invalid', 0],
  ]) {
    const bytes = await input(
      `<sheetFormatPr defaultRowHeight="15" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" x14ac:dyDescent="${value}"/>`,
    );
    const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.equal(sheet.properties.dyDescent, expected);
    assert.equal(sheet.getCell('A1').value, 'retained');
  }
});

test('a changed default row height is marked custom so that Excel applies it', async () => {
  const written = async (book) =>
    strFromU8(unzipSync(await book.xlsx.writeBuffer())['xl/worksheets/sheet1.xml']).match(
      /<sheetFormatPr [^>]*>/,
    )[0];
  const book = new Workbook();
  const sheet = book.addWorksheet('Data', { properties: { defaultRowHeight: 40 } });
  assert.match(await written(book), /defaultRowHeight="40" customHeight="1"/);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().properties.defaultRowHeight, 40);
  assert.equal(await written(copy), await written(book));
  sheet.properties.defaultRowHeight = 15;
  assert.doesNotMatch(await written(book), /customHeight/);

  const bytes = new stream.xlsx.WorkbookWriter({});
  bytes.addWorksheet('Data', { properties: { defaultRowHeight: 40 } }).commit();
  await bytes.commit();
  const raw = strFromU8(unzipSync(bytes.stream.read())['xl/worksheets/sheet1.xml']);
  assert.match(raw, /<sheetFormatPr [^>]*customHeight="1"/);
});

test('row heights have no upper bound', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data', { properties: { defaultRowHeight: 409.5 } });
  sheet.addRow([1]).height = 409.5;
  sheet.addRow([2]).height = 600;
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getRow(1).height, 409.5);
  assert.equal(copy.getRow(2).height, 600);
  assert.equal(copy.properties.defaultRowHeight, 409.5);
  for (const value of [-1, Infinity, NaN]) {
    assert.throws(() => (sheet.getRow(1).height = value), RangeError);
    assert.throws(
      () => book.addWorksheet('Bad', { properties: { defaultRowHeight: value } }),
      RangeError,
    );
  }
});

test('both writers mark the descent namespace as one that readers may skip', async () => {
  const book = new Workbook();
  book.addWorksheet();
  const streamed = new stream.xlsx.WorkbookWriter({ stream: new PassThrough() });
  const chunks = [];
  streamed.stream.on('data', (chunk) => chunks.push(chunk));
  streamed.addWorksheet().commit();
  await streamed.commit();
  for (const bytes of [await book.xlsx.writeBuffer(), Buffer.concat(chunks)]) {
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    const root = xml.match(/<worksheet [^>]*>/)[0];
    assert.match(
      root,
      /xmlns:mc="http:\/\/schemas\.openxmlformats\.org\/markup-compatibility\/2006"/,
    );
    assert.match(
      root,
      /xmlns:x14ac="http:\/\/schemas\.microsoft\.com\/office\/spreadsheetml\/2009\/9\/ac"/,
    );
    assert.match(root, /mc:Ignorable="x14ac"/);
    assert.equal(xml.split('xmlns:x14ac').length, 2);
  }
});
