import { unzipSync, zipSync } from 'fflate';

// ExcelJS 4.4.0 can reach a worksheet before it sees workbook.xml or the
// string table. Keep each ZIP member's original bytes for paired API tests.
export function metadataFirst(bytes) {
  const parts = unzipSync(bytes);
  const first = {};
  for (const path of ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/sharedStrings.xml'])
    if (parts[path]) first[path] = parts[path];
  return Buffer.from(zipSync({ ...first, ...parts }));
}
