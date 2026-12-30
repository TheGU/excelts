import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const prefix = process.argv.slice(2).find((arg) => arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));
const defaults = {
  defaultRowHeight: 15,
  outlineLevelRow: 0,
  outlineLevelCol: 0,
  dyDescent: 55,
};
const custom = {
  defaultRowHeight: 18.5,
  defaultColWidth: 12.25,
  outlineLevelRow: 2,
  outlineLevelCol: 3,
  tabColor: { argb: 'FF336699' },
  dyDescent: 0.25,
};
const fields = Object.keys(custom);

function check(sheet, expected) {
  for (const key of fields) {
    assert.deepEqual(sheet.properties[key], expected[key], key);
  }
}

for (const writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new writer.stream.xlsx.WorkbookWriter() : new writer.Workbook();
    const basic = book.addWorksheet('Defaults');
    const tuned = book.addWorksheet('Custom', { properties: structuredClone(custom) });
    check(basic, defaults);
    check(tuned, custom);
    if (streaming) {
      basic.addRow(['defaults']).commit();
      tuned.addRow(['custom']).commit();
      await book.commit();
    } else {
      basic.addRow(['defaults']);
      tuned.addRow(['custom']);
    }
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const reader of libraries) {
      const copy = await new reader.Workbook().xlsx.load(bytes);
      check(copy.getWorksheet('Defaults'), defaults);
      check(copy.getWorksheet('Custom'), custom);
    }
  }
}

// Keep an existing sheetFormatPr while removing only its descent attribute.
const book = new ExcelJS.Workbook();
book.addWorksheet('Format', { properties: { defaultRowHeight: 16.5 } });
const archive = unzipSync(await book.xlsx.writeBuffer());
const xml = strFromU8(archive['xl/worksheets/sheet1.xml']);
assert.match(xml, / x14ac:dyDescent="55"/);
archive['xl/worksheets/sheet1.xml'] = strToU8(xml.replace(' x14ac:dyDescent="55"', ''));
const omitted = zipSync(archive);
const noFormat = xml.replace(/<sheetFormatPr [^>]*\/>/, '');
assert.doesNotMatch(noFormat, /<sheetFormatPr/);
archive['xl/worksheets/sheet1.xml'] = strToU8(noFormat);
const absent = zipSync(archive);
for (const reader of libraries) {
  const result = await new reader.Workbook().xlsx.load(omitted);
  assert.equal(result.getWorksheet('Format').properties.defaultRowHeight, 16.5);
  assert.equal(result.getWorksheet('Format').properties.dyDescent, 0);
  const skipped = await new reader.Workbook().xlsx.load(omitted, {
    ignoreNodes: ['sheetFormatPr'],
  });
  const missing = await new reader.Workbook().xlsx.load(absent);
  for (const copy of [skipped, missing]) {
    check(copy.getWorksheet('Format'), reader === ExcelJS ? {} : defaults);
  }
}

// A definition without a width leaves the default width of the sheet alone. ExcelJS
// writes 9 over it once the column has a format, is hidden or belongs to a group.
const columns = [
  { header: 'Id', key: 'id' },
  { header: 'Name', width: 12 },
  { key: 'gap' },
  { header: 'Format', style: { numFmt: '0.00' } },
  { header: 'Hidden', hidden: true },
  { header: 'Group', outlineLevel: 1 },
];
const definitions = [];
for (const writer of libraries)
  for (const streaming of [false, true])
    for (const defaultColWidth of [undefined, 20]) {
      const book = streaming
        ? new writer.stream.xlsx.WorkbookWriter({ useStyles: true })
        : new writer.Workbook();
      const sheet = book.addWorksheet('Widths', { properties: { defaultColWidth } });
      sheet.columns = structuredClone(columns);
      if (streaming) await book.commit();
      const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
      const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
      definitions.push(
        Array.from(xml.matchAll(/<col [^>]*>/g), ([tag]) =>
          tag
            .match(/\w+="[^"]*"/g)
            .sort()
            .join(' '),
        ),
      );
    }
const [expected] = definitions;
assert.equal(expected.length, 4);
const kept = expected.map((record) =>
  record.replace('customWidth="1" ', '').replace('width="9"', 'width="20"'),
);
kept[0] = expected[0];
let index = 0;
for (const writer of libraries)
  for (const _streaming of [false, true])
    for (const own of [false, writer !== ExcelJS])
      assert.deepEqual(definitions[index++], own ? kept : expected);
assert.equal(index, definitions.length);

console.log(
  `Checked worksheet properties through ${2 * libraries.length ** 2} document and streaming transfers and omitted descent`,
);
