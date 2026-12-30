import { spawnSync } from 'node:child_process';
import { Workbook } from '@thegu/excelts';
import { resourceUsage } from 'node:process';
import { fileURLToPath } from 'node:url';

const child = process.argv[2];
const rows = Number(process.env.BENCH_ROWS ?? 5000);
const columns = Number(process.env.BENCH_COLUMNS ?? 10);
if (
  !Number.isInteger(rows) ||
  rows < 1 ||
  rows > 1048576 ||
  !Number.isInteger(columns) ||
  columns < 1 ||
  columns > 16384
) {
  throw new RangeError('Benchmark dimensions must fit the Excel grid');
}
if (child) {
  if (child !== 'dense' && child !== 'sparse') throw new Error('Choose dense or sparse');
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (let r = 0; r < rows; r++) {
    const values = Array.from({ length: columns }, (_, c) =>
      child === 'dense' || (r + c) % 20 === 0 ? `r${r}-c${c}` : undefined,
    );
    sheet.addRow(values);
  }
  const start = performance.now();
  const bytes = await workbook.xlsx.writeBuffer();
  const elapsedMs = performance.now() - start;
  process.stdout.write(
    JSON.stringify({
      case: child,
      rows,
      columns,
      bytes: bytes.byteLength,
      elapsedMs: +elapsedMs.toFixed(2),
      peakRssBytes: resourceUsage().maxRSS * 1024,
    }),
  );
} else {
  for (const name of ['dense', 'sparse']) {
    const result = spawnSync(process.execPath, [fileURLToPath(import.meta.url), name], {
      encoding: 'utf8',
      env: process.env,
    });
    if (result.error) throw result.error;
    if (result.status !== 0) throw new Error(result.stderr || `Benchmark child failed: ${name}`);
    process.stdout.write(`${result.stdout}\n`);
  }
}
