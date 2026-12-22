import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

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

test('explicit font descent accepts fractions and rejects negative or nonnumeric input', async () => {
  const book = new Workbook();
  for (const value of ['0.25', '-1', 'invalid']) {
    const bytes = await input(
      `<sheetFormatPr defaultRowHeight="15" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" x14ac:dyDescent="${value}"/>`,
    );
    if (value === '0.25') await book.xlsx.load(bytes);
    else await assert.rejects(book.xlsx.load(bytes), { code: 'DATA' });
    assert.equal(book.getWorksheet().properties.dyDescent, 0.25);
  }
});
