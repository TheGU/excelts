// Alternate high-cardinality identifiers and a small set of repeated labels.
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { stream } from '@thegu/excelts';

const rows = 50000;
const labels = Array.from({ length: 5 }, (_, i) => 'Group ' + i);
const text = (r) => (r % 2 === 0 ? labels[r % labels.length] : 'ID-' + r);
const directory = await mkdtemp(join(tmpdir(), 'excelts-switch-'));
const filename = join(directory, 'mixed.xlsx');
try {
  const writer = new stream.xlsx.WorkbookWriter({ filename });
  const sheet = writer.addWorksheet('Mixed');
  for (let r = 1; r <= rows; r++) {
    const row = sheet.addRow([r, text(r)]);
    sheet.useSharedStrings = r % 2 === 0;
    row.commit();
    assert.equal(sheet.findRow(r), undefined);
  }
  await writer.commit();
  const reader = new stream.xlsx.WorkbookReader(filename, {
    sharedStrings: 'cache',
    limits: { timeoutMs: 120000 },
  });
  let seen = 0;
  for await (const tab of reader) {
    for await (const row of tab) {
      seen++;
      assert.equal(row.number, seen);
      assert.equal(row.getCell(1).value, seen);
      assert.equal(row.getCell(2).value, text(seen));
    }
  }
  assert.equal(seen, rows);
  assert.deepEqual(reader.sharedStrings.slice().sort(), labels);
  console.log(
    process.version,
    'verified',
    seen,
    'mixed rows and',
    reader.sharedStrings.length,
    'shared strings',
  );
} finally {
  await rm(directory, { recursive: true, force: true });
}
