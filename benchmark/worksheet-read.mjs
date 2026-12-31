// See docs/BENCHMARKS.md. Generate once, then time each reader in a fresh process.
import assert from 'node:assert/strict';
import { createWriteStream, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { unzipSync, zipSync } from 'fflate';
import { metadataFirst, realWorksheetReader } from '../test/reader-fixture.mjs';

const [, , mode, path, prefix] = process.argv;
assert.ok(
  path && ['generate', 'workbook', 'xml', 'reference', 'reference-workbook'].includes(mode),
);
const rows = Number(process.env.BENCH_ROWS ?? 50000);
assert.ok(Number.isInteger(rows) && rows > 0 && rows <= 1048576);
const layouts = [
  { numbers: 12, strings: 6, dates: 5 },
  { numbers: 7, strings: 4, dates: 3 },
];
function values({ numbers, strings, dates }, row) {
  const result = [];
  for (let i = 0; i < numbers; i++) result.push(row * 100 + i);
  for (let i = 0; i < strings; i++) result.push('label ' + ((row + i) % 200));
  for (let i = 0; i < dates; i++) result.push(new Date(Date.UTC(2025, 0, 1, 0, row, i)));
  result.push(row % 2 === 0);
  return result;
}

function exceljs() {
  const ref = createRequire(resolve(prefix, 'package.json'));
  assert.equal(ref('exceljs/package.json').version, '4.4.0');
  return ref('exceljs');
}

if (mode === 'generate') {
  const { WorkbookWriter } = exceljs().stream.xlsx;
  const book = new WorkbookWriter({
    stream: createWriteStream(path, { flags: 'wx' }),
    useStyles: true,
    useSharedStrings: true,
  });
  for (const layout of layouts) {
    const sheet = book.addWorksheet();
    for (let r = 1; r <= rows; r++) sheet.addRow(values(layout, r)).commit();
    sheet.commit();
  }
  await book.commit();
} else {
  const lib = mode.startsWith('reference') ? exceljs() : await import('@thegu/excelts');
  const bytes = readFileSync(path);
  const options = { worksheets: 'emit', sharedStrings: 'cache', styles: 'cache' };
  let sheets;
  if (mode === 'reference-workbook') {
    sheets = new lib.stream.xlsx.WorkbookReader(Readable.from([bytes]), options);
  } else if (mode === 'workbook') {
    sheets = new lib.stream.xlsx.WorkbookReader(new Blob([bytes]), options);
  } else {
    // Prime both caches using just the metadata. Time the same XML in 16 KiB chunks.
    const parts = unzipSync(bytes);
    const xml = layouts.map((_, i) => {
      const name = 'xl/worksheets/sheet' + (i + 1) + '.xml';
      const part = parts[name];
      parts[name] = Buffer.from(
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>',
      );
      return Buffer.from(part.buffer, part.byteOffset, part.byteLength);
    });
    const workbook = new lib.stream.xlsx.WorkbookReader(
      Readable.from([metadataFirst(zipSync(parts))]),
      options,
    );
    await workbook.read();
    const Sheet = await realWorksheetReader(lib);
    async function* chunks(part) {
      for (let i = 0; i < part.length; i += 16384) yield part.subarray(i, i + 16384);
    }
    sheets = xml.map(
      (part, i) => new Sheet({ workbook, id: i + 1, iterator: chunks(part), options }),
    );
  }
  const start = performance.now();
  let count = 0,
    cells = 0;
  for await (const sheet of sheets) {
    const layout = layouts[count++];
    let seen = 0;
    for await (const row of sheet) {
      assert.equal(row.number, ++seen);
      const expected = values(layout, seen);
      assert.equal(row.cellCount, expected.length);
      for (let i = 0; i < expected.length; i++) {
        const actual = row.getCell(i + 1).value;
        const value = expected[i];
        if (value instanceof Date) assert.equal(actual.getTime(), value.getTime());
        else assert.equal(actual, value);
      }
      cells += expected.length;
    }
    assert.equal(seen, rows);
  }
  const elapsedMs = Math.round(performance.now() - start);
  assert.equal(count, layouts.length);
  console.log(
    JSON.stringify({
      mode,
      rows: rows * count,
      cells,
      elapsedMs,
      peakRssKiB: process.resourceUsage().maxRSS,
      node: process.version,
    }),
  );
}
