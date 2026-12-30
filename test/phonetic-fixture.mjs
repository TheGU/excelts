import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook } from '@thegu/excelts';

const guides =
  '<rPh sb="0" eb="1"><t>とう</t></rPh><rPh sb="1" eb="2"><t>きょう</t></rPh>' +
  '<phoneticPr fontId="0" type="Hiragana" alignment="center"/>';

export async function phoneticBytes(useSharedStrings, suffix = guides) {
  const book = new Workbook();
  book
    .addWorksheet('Labels')
    .addRow(['東京', { richText: [{ text: '東', font: { bold: true } }, { text: '京' }] }]);
  const files = unzipSync(await book.xlsx.writeBuffer({ useSharedStrings }));
  const key = useSharedStrings ? 'xl/sharedStrings.xml' : 'xl/worksheets/sheet1.xml';
  const end = useSharedStrings ? '</si>' : '</is>';
  const xml = strFromU8(files[key]);
  assert.equal(xml.split(end).length, 3);
  files[key] = strToU8(xml.replaceAll(end, suffix + end));
  return zipSync(files);
}
