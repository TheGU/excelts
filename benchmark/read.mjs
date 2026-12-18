// Invoked by benchmark/stream.mjs in a fresh process with a generated workbook.
import assert from 'node:assert/strict';
import { stream } from 'excelts';
const [, , file, rowCount, colCount] = process.argv;
const rows = Number(rowCount),
  columns = Number(colCount);
const start = performance.now();
let seen = 0;
const reader = new stream.xlsx.WorkbookReader(file, {
  limits: {
    maxInputBytes: 64 * 1024 * 1024,
    maxEntryBytes: 256 * 1024 * 1024,
    maxExpandedBytes: 300 * 1024 * 1024,
    maxCells: rows * columns,
    maxElements: rows * (columns * 3 + 1) + 10000,
    maxText: rows * columns * 48 + 100000,
    maxRows: rows,
    timeoutMs: 120000,
  },
});
for await (const sheet of reader) {
  for await (const row of sheet) {
    seen++;
    assert.equal(row.number, seen);
    assert.equal(row.cellCount, columns);
    for (let i = 0; i < columns; i++)
      assert.equal(row.getCell(i + 1).value, i % 2 ? seen * columns + i : 'r' + seen + 'c' + i);
  }
}
assert.equal(seen, rows);
console.log(
  JSON.stringify({
    mode: 'read',
    rows,
    columns,
    elapsedMs: Math.round(performance.now() - start),
    peakRssBytes: process.resourceUsage().maxRSS * 1024,
    node: process.version,
  }),
);
