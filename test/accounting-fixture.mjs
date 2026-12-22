import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const accountingIds = [5, 6, 7, 8, 41, 42, 43, 44];

// Use the writer's actual cell style order. Neither library has an API for
// choosing the locale-dependent built-in number format by ID.
export async function accountingBytes(Lib, date1904 = false, configure) {
  const book = new Lib.Workbook();
  book.properties.date1904 = date1904;
  const sheet = book.addWorksheet('Accounting');
  for (const [i, id] of accountingIds.entries()) {
    const row = sheet.addRow([-1234.56, -1234.56, -1234.56]);
    row.getCell(1).numFmt = '0"currency' + id + '"';
    row.getCell(2).font = { bold: true };
  }
  configure?.(sheet);
  const files = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  let xml = strFromU8(files['xl/styles.xml']);
  const formats = [
    ...xml.matchAll(/<numFmt numFmtId="(\d+)" formatCode="0&quot;currency(\d+)&quot;"\/>/g),
  ];
  assert.equal(formats.length, accountingIds.length);
  for (const [, custom, builtin] of formats) {
    xml = xml.replaceAll('numFmtId="' + custom + '"', 'numFmtId="' + builtin + '"');
  }
  files['xl/styles.xml'] = strToU8(xml.replace(/<numFmts\b.*?<\/numFmts>/, ''));
  return zipSync(files);
}

export function exportedNumberFormats(bytes) {
  const files = unzipSync(new Uint8Array(bytes));
  const xfs = strFromU8(files['xl/styles.xml']).match(/<cellXfs\b.*?<\/cellXfs>/)[0];
  const ids = Array.from(xfs.matchAll(/numFmtId="(\d+)"/g), (m) => Number(m[1]));
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  const cells = new Map(
    Array.from(xml.matchAll(/<c r="([A-Z]+\d+)"(?: s="(\d+)")?/g), (m) => [
      m[1],
      ids[Number(m[2] ?? 0)],
    ]),
  );
  return { cells, xml, ids };
}
