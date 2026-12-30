#!/usr/bin/env node
// Compare editable rich text values across document and streaming XLSX transfers.
// Usage: node test/compare-rich-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const expectedRuns = [
  { text: 'First edited', font: { bold: true, color: { argb: 'FF118855' } } },
  { text: ' second', font: { italic: true, color: { argb: 'FF663399' } } },
  { text: ' appended', font: { underline: true, color: { argb: 'FFAA5500' } } },
];
const display = 'First edited second appended';

function richValue() {
  return {
    richText: [
      { text: 'First', font: { bold: false, color: { argb: 'FFFF0000' } } },
      { text: ' second', font: { italic: true, color: { argb: 'FF0000FF' } } },
    ],
  };
}

function inspect(cell) {
  assert.deepEqual(cell.value.richText, expectedRuns);
  assert.equal(cell.text, display);
}

function edit(shared) {
  const value = shared.richText[0];
  value.text = 'First edited';
  value.font.bold = true;
  value.font.color.argb = 'FF118855';
  shared.richText[1].font.color.argb = 'FF663399';
  shared.richText.push({
    text: ' appended',
    font: { underline: true, color: { argb: 'FFAA5500' } },
  });
}

function storage(bytes) {
  const files = unzipSync(bytes);
  const sheet = strFromU8(files['xl/worksheets/sheet1.xml']);
  const cells = Object.fromEntries(
    ['A1', 'B1'].map((address) => {
      const match = sheet.match(new RegExp(`<c\\b(?=[^>]*\\br="${address}")[^>]*>`));
      assert.ok(match, `Missing ${address} cell XML`);
      return [address, match[0]];
    }),
  );
  const kinds = Object.fromEntries(
    Object.entries(cells).map(([address, xml]) => [
      address,
      /\bt="s"/.test(xml) ? 'shared' : /\bt="inlineStr"/.test(xml) ? 'inline' : 'other',
    ]),
  );
  assert.equal(kinds.A1, kinds.B1, `Rich text cells use mixed storage: ${JSON.stringify(kinds)}`);
  return kinds.A1;
}

async function create(Lib, streaming, useSharedStrings) {
  const options = { useSharedStrings };
  const book = streaming ? new Lib.stream.xlsx.WorkbookWriter(options) : new Lib.Workbook();
  const sheet = book.addWorksheet('Rich');
  sheet.addRow([11, 22]);
  const shared = richValue();
  sheet.getCell('A1').value = shared;
  sheet.getCell('B1').value = shared;
  assert.equal(sheet.getCell('A1').value, shared);
  assert.equal(sheet.getCell('B1').value, shared);
  edit(shared);
  inspect(sheet.getCell('A1'));
  inspect(sheet.getCell('B1'));
  if (streaming) sheet.commit();
  const bytes = streaming
    ? (await book.commit(), book.stream.read())
    : await book.xlsx.writeBuffer({ useSharedStrings });
  const kind = storage(bytes);
  // ExcelJS document export always uses the shared table for this fixture.
  assert.equal(kind, useSharedStrings || (!streaming && Lib === ExcelJS) ? 'shared' : 'inline');
  return { bytes, kind };
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    for (const useSharedStrings of [false, true]) {
      const { bytes, kind } = await create(Writer, streaming, useSharedStrings);
      for (const Reader of libraries) {
        const copy = await new Reader.Workbook().xlsx.load(bytes);
        const sheet = copy.getWorksheet('Rich');
        assert.equal(sheet.getCell('A1').value.richText[0].text, 'First edited');
        inspect(sheet.getCell('A1'));
        inspect(sheet.getCell('B1'));
        if (kind === 'shared') {
          assert.equal(sheet.getCell('A1').value, sheet.getCell('B1').value);
          sheet.getCell('A1').value.richText[0].text = 'Shared after load';
          assert.equal(sheet.getCell('B1').text, 'Shared after load second appended');
        } else if (kind === 'inline') {
          assert.notEqual(sheet.getCell('A1').value, sheet.getCell('B1').value);
          sheet.getCell('A1').value.richText[0].text = 'Inline after load';
          assert.equal(sheet.getCell('B1').text, display);
        }
        const saved = await copy.xlsx.writeBuffer();
        for (const Next of libraries) {
          const reloaded = (await new Next.Workbook().xlsx.load(saved)).getWorksheet('Rich');
          const text = (kind === 'shared' ? 'Shared' : 'Inline') + ' after load second appended';
          assert.equal(reloaded.getCell('A1').text, text);
          assert.equal(reloaded.getCell('B1').text, kind === 'shared' ? text : display);
          assert.equal(reloaded.getCell('A1').value.richText[0].font.color.argb, 'FF118855');
        }
      }
    }
  }
}

console.log(
  `Verified rich text edits across ${libraries.length ** 2 * 4} writer-reader cases and ${libraries.length ** 3 * 4} second saves`,
);
