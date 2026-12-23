import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { unzipSync, zipSync } from 'fflate';

// ExcelJS 4.4.0 can reach a worksheet before it sees workbook.xml,
// styles or strings. Keep each ZIP member's original bytes for paired API tests.
export function metadataFirst(bytes) {
  const parts = unzipSync(bytes);
  const first = {};
  for (const path of [
    'xl/workbook.xml',
    'xl/_rels/workbook.xml.rels',
    'xl/styles.xml',
    'xl/sharedStrings.xml',
  ])
    if (parts[path]) first[path] = parts[path];
  return Buffer.from(zipSync({ ...first, ...parts }));
}

// ExcelJS declares the direct worksheet constructor but only exposes it
// through a streamed sheet. Drain the workbook before reusing the class.
export async function realWorksheetReader(Reader) {
  const book = new Reader.Workbook();
  book.addWorksheet('First').addRow(['one']);
  const archive = await book.xlsx.writeBuffer();
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([metadataFirst(archive)]), {
    worksheets: 'emit',
  });
  let ctor;
  for await (const sheet of reader) {
    ctor = sheet.constructor;
    for await (const row of sheet) assert.equal(row.getCell(1).value, 'one');
  }
  if (ctor) return ctor;
  throw new Error('Expected a worksheet from the streaming workbook reader');
}
