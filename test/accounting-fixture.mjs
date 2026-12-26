import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const accountingIds = [5, 6, 7, 8, 41, 42, 43, 44];

export const localeIds = [
  27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 67,
  68, 69, 70, 81,
];

/** East Asian dates (ECMA-376, 18.8.30). ExcelJS 4.4.0 reads them as numbers. */
export const isLocaleDate = (id) => (id >= 27 && id <= 36) || (id >= 50 && id <= 58);
/** The date behind a serial number of the fixtures. */
export const serialDate = (serial, date1904 = false) =>
  new Date(Date.UTC(1899, 11, 30) + (serial + (date1904 ? 1462 : 0)) * 86_400_000);

export function accountingBytes(Lib, date1904 = false, configure) {
  return builtinBytes(
    Lib,
    'Accounting',
    accountingIds,
    date1904,
    (sheet, id) => {
      const row = sheet.addRow([-1234.56, -1234.56, -1234.56]);
      row.getCell(1).numFmt = '0"builtin' + id + '"';
      row.getCell(2).font = { bold: true };
    },
    configure,
  );
}

export function localeBytes(Lib, date1904 = false, ids = localeIds) {
  return builtinBytes(Lib, 'Locale', ids, date1904, (sheet, id, i) => {
    const row = sheet.addRow([45292.5, { formula: 'A' + (i + 1), result: 0.5 }, 45292.5]);
    row.getCell(1).numFmt = row.getCell(2).numFmt = '0"builtin' + id + '"';
  });
}

// Substitute the locale IDs in the writer's actual cell style order.
async function builtinBytes(Lib, name, ids, date1904, addRow, configure) {
  const book = new Lib.Workbook();
  book.properties.date1904 = date1904;
  const sheet = book.addWorksheet(name);
  for (const [i, id] of ids.entries()) addRow(sheet, id, i);
  configure?.(sheet);
  const files = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  let xml = strFromU8(files['xl/styles.xml']);
  const formats = [
    ...xml.matchAll(/<numFmt numFmtId="(\d+)" formatCode="0&quot;builtin(\d+)&quot;"\/>/g),
  ];
  assert.equal(formats.length, ids.length);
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
