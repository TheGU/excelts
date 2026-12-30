// Compare workbook metadata visible on streaming readers at each parse stage.
// Usage: node test/compare-reader-model.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';
import { unzipSync, strFromU8 } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

async function bytesFor(Library, streaming, minimal) {
  const writer = streaming
    ? new Library.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Library.Workbook();
  if (!minimal) {
    writer.properties = { date1904: true };
    writer.views = [{ x: 120, y: 240, width: 14000, height: 9000, firstSheet: 0, activeTab: 1 }];
    writer.addWorksheet('Hidden', { state: 'hidden' }).getCell('A1').value = new Date(
      '2024-01-02T03:04:05Z',
    );
    writer.addWorksheet('Visible').getCell('B2').value = 'named';
    writer.definedNames.add('Visible!$B$2', 'ChosenCell');
  } else writer.addWorksheet('Bare').getCell('A1').value = 1;
  if (!streaming) return writer.xlsx.writeBuffer();
  await writer.commit();
  return writer.stream.read();
}

async function inspect(Reader, bytes, ignore, expected, label) {
  const input = metadataFirst(bytes);
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([input]), {
    entries: 'emit',
    worksheets: ignore ? 'ignore' : 'emit',
    sharedStrings: 'cache',
    styles: 'cache',
  });
  assert.equal(reader.model, undefined, `${label}: before parse`);
  let entries = 0;
  const seen = [];
  reader.on('entry', (info) => {
    if (info.type === 'workbook') {
      assert.equal(reader.model, undefined, `${label}: workbook entry`);
      entries++;
    }
  });
  for await (const sheet of reader) {
    seen.push(sheet.name);
    assert.deepEqual(reader.model, expected, `${label}: model while visiting ${sheet.name}`);
    for await (const row of sheet) void row;
  }
  assert.equal(entries, 1);
  assert.deepEqual(reader.model, expected, `${label}: after parse`);
  const names = expected.sheets.map((sheet) => sheet.name);
  if (ignore) assert.deepEqual(seen, []);
  else {
    // With the metadata first, ExcelJS 4.4.0 often loses the sheets after the first.
    if (Reader === ExcelJS && seen.length) names.length = seen.length;
    assert.deepEqual(seen, names);
  }
}

let cases = 0;
for (const [writerName, Writer] of libraries) {
  for (const streaming of [false, true]) {
    for (const minimal of [false, true]) {
      const bytes = await bytesFor(Writer, streaming, minimal);
      const xml = strFromU8(unzipSync(bytes)['xl/workbook.xml']);
      const expected = await new ExcelJS.Workbook().xlsx.parseWorkbook(Readable.from([xml]));
      if (!minimal) {
        assert.equal(expected.properties.date1904, !(streaming && Writer === ExcelJS));
        assert.deepEqual(
          expected.sheets.map((s) => [s.name, s.state ?? 'visible']),
          [
            ['Hidden', 'hidden'],
            ['Visible', 'visible'],
          ],
        );
        assert.ok(expected.sheets.every((sheet) => /^rId\d+$/.test(sheet.rId)));
        assert.notEqual(expected.sheets[0].rId, expected.sheets[1].rId);
        assert.equal(expected.views[0].activeTab, 1);
        assert.equal(expected.definedNames[0].name, 'ChosenCell');
      } else {
        assert.equal(expected.properties.date1904 ?? false, false);
        assert.equal(expected.views, undefined);
        assert.equal(expected.definedNames, undefined, 'minimal workbook omits defined names');
      }
      for (const [readerName, Reader] of libraries) {
        for (const ignore of [false, true]) {
          await inspect(
            Reader,
            bytes,
            ignore,
            expected,
            `${writerName}/streaming=${streaming}/minimal=${minimal}/${readerName}/ignore=${ignore}`,
          );
          cases++;
        }
      }
    }
  }
}
console.log(`Verified ${cases} streaming reader model cases`);
