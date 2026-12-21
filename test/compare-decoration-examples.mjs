// ExcelJS 4.4.0 README, Borders, Fills, Rich Text, Rich Text Value and Cell Protection.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import * as ExcelTS from 'excelts';
import { addDecorationExamples, borders, fills, richValues } from './decoration-examples.mjs';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];

function check(book, { opaque, omitted = false, repeated = false }) {
  const expected = fills();
  if (opaque) expected[2].fgColor.argb = 'FFF08080';
  for (const name of ['Decorated', 'Blank styles']) {
    const sheet = book.getWorksheet(name);
    const missing = omitted && name === 'Blank styles';
    for (const [address, border] of Object.entries(borders())) {
      assert.deepEqual(sheet.getCell(address).border, missing ? undefined : border, address);
    }
    expected.forEach((fill, i) => {
      const cell = sheet.getCell(i + 1, 1);
      assert.equal(cell.value, name === 'Decorated' ? i + 1 : null);
      assert.deepEqual(cell.fill, missing ? undefined : fill, cell.address);
    });
    assert.deepEqual(
      sheet.getCell('A1').protection,
      missing ? undefined : { locked: false, hidden: true },
    );
  }
  const rich = book.getWorksheet('Rich values');
  const values = richValues();
  for (const i of [0, 1]) {
    const cell = rich.getCell(i + 1, 1);
    assert.equal(cell.type, ExcelJS.ValueType.RichText);
    assert.deepEqual(cell.value, values[repeated ? 0 : i]);
    assert.equal(
      cell.text,
      i === 0 || repeated ? 'This is a colorful text with in-cell format' : 'This is italic',
    );
  }
}
for (const writer of libraries) {
  for (const streaming of [false, true]) {
    for (const useSharedStrings of [false, true]) {
      const options = { useStyles: true, useSharedStrings };
      const book = streaming
        ? new writer.stream.xlsx.WorkbookWriter(options)
        : new writer.Workbook();
      addDecorationExamples(book);
      check(book, { opaque: writer === ExcelTS });
      if (streaming) await book.commit();
      const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer(options);
      const files = unzipSync(bytes);
      const xml = strFromU8(files['xl/worksheets/sheet3.xml']);
      const repeated = writer === ExcelJS && streaming && useSharedStrings;
      const shared = useSharedStrings || (writer === ExcelJS && !streaming);
      if (shared) {
        const ids = Array.from(xml.matchAll(/<c [^>]*t="s"><v>(\d+)<\/v>/g), (match) => match[1]);
        assert.equal(ids.length, 2);
        assert.equal(ids[0] === ids[1], repeated);
      } else assert.equal(xml.match(/t="inlineStr"/g).length, 2);
      for (const reader of libraries) {
        const copy = await new reader.Workbook().xlsx.load(bytes);
        check(copy, {
          opaque: writer === ExcelTS || reader === ExcelTS,
          omitted: writer === ExcelJS && streaming,
          repeated,
        });
      }
    }
  }
}
console.log(
  'Verified five formatting examples with shared and inline strings in 16 workbook transfers',
);
