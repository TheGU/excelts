import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';
import { Budget, streamingDefaults } from '../lib/xlsx/reader/budget.js';

const sheetPath = 'xl/worksheets/sheet1.xml';
const list = (count, item) => Array.from({ length: count }, (_, i) => item(i + 1)).join('');

async function packaged(files) {
  const book = new Workbook();
  book.addWorksheet('Data').getCell('A1').value = 1;
  return zipSync({ ...unzipSync(await book.xlsx.writeBuffer()), ...files });
}

test('a workbook with thousands of merges, rules, links and rows of cells loads by default', async () => {
  const n = 12_000;
  const rows = 14_000;
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const bytes = await packaged({
    [sheetPath]: strToU8(
      `<worksheet xmlns="${main}" xmlns:r="${rels}"><sheetData>` +
        list(rows, (r) => `<row r="${r}">${'<c><v>1</v></c>'.repeat(19)}</row>`) +
        `</sheetData><mergeCells>${list(n, (r) => `<mergeCell ref="U${r}:V${r}"/>`)}</mergeCells>` +
        list(
          n,
          (r) =>
            `<conditionalFormatting sqref="A${r}"><cfRule type="expression" priority="${r}"><formula>A${r}&gt;1</formula></cfRule></conditionalFormatting>`,
        ) +
        `<dataValidations>${list(n, (r) => `<dataValidation type="whole" sqref="C${r}:D${r}"><formula1>1</formula1></dataValidation>`)}</dataValidations>` +
        `<hyperlinks>${list(n, (r) => `<hyperlink ref="A${r}" r:id="rId${r}"/>`)}</hyperlinks></worksheet>`,
    ),
    'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list(n, (r) => `<Relationship Id="rId${r}" Type="${rels}/hyperlink" Target="https://example.org/${r}" TargetMode="External"/>`)}</Relationships>`,
    ),
  });
  const sheet = (await new Workbook().xlsx.load(bytes)).worksheets[0];
  assert.equal(sheet.actualRowCount, rows);
  assert.equal(sheet.model.merges.length, n);
  assert.equal(sheet.conditionalFormattings.length, n);
  assert.equal(sheet.dataValidations.find('D' + n).type, 'whole');
  assert.equal(sheet.getCell('A' + n).hyperlink, 'https://example.org/' + n);
  let cells = 0;
  for await (const tab of new stream.xlsx.WorkbookReader(Readable.from([bytes])))
    for await (const row of tab) cells += row.cellCount;
  assert.equal(cells, rows * 19);
});

test('the streaming reader has room for a sheet of full height and a caller can lower it', () => {
  const room = streamingDefaults;
  assert.ok(room.maxRows >= 1_048_576);
  assert.ok(room.maxCells >= 1_048_576 * 20);
  assert.ok(room.maxElements >= room.maxCells * 2 + room.maxRows);
  const { maxCells, maxText } = new Budget({ limits: { maxCells: 7 } }, streamingDefaults).limits;
  assert.deepEqual([maxCells, maxText], [7, room.maxText]);
});

test('an archive cannot reserve memory for more bytes than it can hold', async () => {
  const claim = async (size) => {
    const bytes = await packaged({});
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
    for (let at = 0; at < bytes.length - 46; at++) {
      const signature = view.getUint32(at);
      const header = { 0x504b0304: [22, 26, 30], 0x504b0102: [24, 28, 46] }[signature];
      if (!header) continue;
      const [sizeAt, lengthAt, nameAt] = header;
      const name = bytes.subarray(at + nameAt, at + nameAt + view.getUint16(at + lengthAt, true));
      if (strFromU8(name) === sheetPath) view.setUint32(at + sizeAt, size, true);
    }
    return bytes;
  };
  const before = process.memoryUsage().arrayBuffers;
  const reads = [
    (bytes) => new Workbook().xlsx.load(bytes),
    (bytes) => new stream.xlsx.WorkbookReader(Readable.from([bytes])).read(),
  ];
  for (const read of reads) {
    await assert.rejects(read(await claim(1_000_000_000)), { code: 'ARCHIVE' });
    await assert.rejects(read(await claim(4_000_000_000)), {
      code: 'LIMIT',
      limit: 'maxEntryBytes',
    });
  }
  assert.ok(process.memoryUsage().arrayBuffers - before < 100_000_000);
});
