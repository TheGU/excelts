import { execFileSync } from 'node:child_process';
import { stream, Workbook } from '@thegu/excelts';
import { mkdtemp, rm, stat } from 'node:fs/promises';
import { createWriteStream } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import assert from 'node:assert/strict';

const rows = Number(process.env.BENCH_ROWS ?? 100000);
const columns = Number(process.env.BENCH_COLUMNS ?? 6);
const mode = process.argv[2] ?? 'stream';
assert.ok(['stream', 'document'].includes(mode));
assert.ok(Number.isInteger(rows) && rows >= 1 && rows <= 1048576);
assert.ok(Number.isInteger(columns) && columns >= 1 && columns <= 16384);
const tuned = process.env.BENCH_ZLIB === '1';
if (tuned) assert.equal(mode, 'stream', 'BENCH_ZLIB requires streaming output');
const zip = tuned
  ? { zlib: { level: 3, windowBits: 13, memLevel: 5, strategy: 1, chunkSize: 2048 } }
  : undefined;
const directory = await mkdtemp(join(tmpdir(), 'excelts-bench-'));
const file = join(directory, 'output.xlsx');
const start = performance.now();
const b =
  mode === 'stream' ? new stream.xlsx.WorkbookWriter({ filename: file, zip }) : new Workbook();
try {
  const sheet = b.addWorksheet('Generated');
  const pipe = process.env.BENCH_PIPE === '1';
  const copy = join(directory, 'sheet.xml');
  if (pipe) {
    assert.equal(mode, 'stream');
    sheet.stream.pipe(createWriteStream(copy, { highWaterMark: 1 }));
  }
  const snapshots = process.env.BENCH_SNAPSHOTS === '1';
  if (snapshots) {
    assert.equal(mode, 'stream');
    sheet.stream.cork();
  }
  for (let r = 1; r <= rows; r++) {
    const row = sheet.addRow(
      Array.from({ length: columns }, (_, c) => (c % 2 ? r * columns + c : 'r' + r + 'c' + c)),
    );
    if (mode === 'stream') row.commit();
    if (snapshots && r % 10000 === 0) {
      const view = sheet.stream.toBuffer();
      assert.ok(view.length > sheet.stream.bufSize);
      assert.ok(view.includes('<row r="' + r + '"'));
      for (let offset = 0; offset < view.length; offset += 32769) {
        assert.deepEqual(sheet.stream.read(32769), view.subarray(offset, offset + 32769));
      }
      assert.equal(sheet.stream.toBuffer()?.length ?? 0, 0);
      view.fill(0);
      sheet.stream.uncork();
      assert.equal(sheet.stream.toBuffer(), null);
      sheet.stream.cork();
    }
  }
  if (mode === 'stream') {
    assert.equal(sheet.findRow(rows), undefined);
    await b.commit();
    if (snapshots) assert.equal(sheet.stream.toBuffer(), null);
  } else await b.xlsx.writeFile(file, { useSharedStrings: false, useStyles: false });
  const elapsed = performance.now() - start;
  console.log(
    JSON.stringify({
      mode,
      zip,
      rows,
      columns,
      worksheetBytes: pipe ? (await stat(copy)).size : undefined,
      elapsedMs: Math.round(elapsed),
      bytes: (await stat(file)).size,
      peakRssBytes: process.resourceUsage().maxRSS * 1024,
      node: process.version,
    }),
  );
  if (process.env.BENCH_VERIFY === 'reader')
    execFileSync(process.execPath, ['benchmark/read.mjs', file, String(rows), String(columns)], {
      stdio: 'inherit',
    });
  if (process.env.BENCH_VERIFY === '1') {
    execFileSync(
      'python3',
      [
        '-c',
        `
import sys
from openpyxl import load_workbook
book = load_workbook(sys.argv[1], read_only=True)
count, width = map(int, sys.argv[2:4])
if sys.argv[4]:
    from zipfile import ZipFile
    with ZipFile(sys.argv[1]) as archive, archive.open("xl/worksheets/sheet1.xml") as part, open(sys.argv[4],"rb") as copy:
        while chunk := part.read(65536):
            assert copy.read(len(chunk)) == chunk
        assert not copy.read(1)
        print('Verified complete worksheet pipe against ZIP entry')
try:
    sheet = book['Generated']
    for n, row in enumerate(sheet.values, 1):
        assert row == tuple(n * width + i if i % 2 else f'r{n}c{i}' for i in range(width)), n
    assert n == count
    print('Verified', n * width, 'values with openpyxl')
finally:
    book.close()
`,
        file,
        String(rows),
        String(columns),
        pipe ? copy : '',
      ],
      { stdio: 'inherit' },
    );
  }
} finally {
  if (mode === 'stream') b.abort();
  await rm(directory, { recursive: true, force: true });
}
