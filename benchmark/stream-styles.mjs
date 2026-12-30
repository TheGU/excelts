// Exercise style registration, row release and cached readback under a small heap.
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { stream } from '@thegu/excelts';

const count = 50000;
const formats = [
  { font: { bold: true }, numFmt: '0.00' },
  { font: { italic: true }, numFmt: '0.00000' },
];
const folder = await mkdtemp(join(tmpdir(), 'excelts-formats-'));
const filename = join(folder, 'formats.xlsx');
let writer;
try {
  writer = new stream.xlsx.WorkbookWriter({ filename, useStyles: true });
  const sheet = writer.addWorksheet('Amounts');
  for (const [index, style] of formats.entries())
    assert.equal(writer.styles.addStyleModel(style), index + 1);
  for (let i = 1; i <= count; i++) {
    const row = sheet.addRow([i]);
    const cell = row.getCell(1);
    const expected = formats[i % 2];
    if (i % 4 < 2) cell.style = expected;
    else {
      const font = {};
      cell.font = font;
      cell.numFmt = expected.numFmt;
      Object.assign(font, expected.font);
      assert.equal(cell.font, font);
    }
    row.commit();
    assert.equal(sheet.findRow(i), undefined);
  }
  await writer.commit();
  assert.equal(writer.styles.getStyleModel(3), null);
  const reader = new stream.xlsx.WorkbookReader(filename, {
    styles: 'cache',
    limits: { timeoutMs: 120000 },
  });
  let seen = 0;
  for await (const tab of reader) {
    assert.equal(reader.styles.getStyleModel(3), null);
    for await (const row of tab) {
      const cell = row.getCell(1);
      assert.equal(cell.value, ++seen);
      const expected = formats[seen % 2];
      assert.equal(cell.numFmt, expected.numFmt);
      assert.deepEqual(cell.font, expected.font);
      assert.equal(reader.styles.getStyleModel(1 + (seen % 2)).numFmt, expected.numFmt);
    }
  }
  assert.equal(seen, count);
  console.log(
    process.version,
    'verified',
    seen,
    'rows with two registered formats and one default',
  );
} finally {
  writer?.abort();
  await rm(folder, { recursive: true, force: true });
}
