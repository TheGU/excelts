// Optional local recalculation check. Requires an English-language soffice.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import ExcelTS from '@thegu/excelts';
import { totalsTable } from './table-examples.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const work = await mkdtemp(join(tmpdir(), 'excelts-totals-'));
try {
  const files = [];
  for (const [name, Writer] of [
    ['candidate', ExcelTS],
    ['reference', ExcelJS],
  ]) {
    const book = new Writer.Workbook();
    const options = totalsTable();
    for (const column of options.columns) delete column.totalsRowResult;
    book.addWorksheet('Stats').addTable(options);
    const file = join(work, name + '.xlsx');
    await book.xlsx.writeFile(file);
    files.push(file);
  }
  execFileSync(
    'soffice',
    [
      '-env:UserInstallation=' + pathToFileURL(join(work, 'profile')).href,
      '--headless',
      '--convert-to',
      'csv',
      '--outdir',
      work,
      ...files,
    ],
    { env: { ...process.env, LC_ALL: 'C.UTF-8', XDG_CACHE_HOME: work } },
  );
  for (const [name, expected] of [
    ['candidate', '2,4'],
    ['reference', '0,2'],
  ]) {
    const csv = await readFile(join(work, name + '.csv'), 'utf8');
    assert.equal(
      csv.trimEnd().split(/\r?\n/).at(-1),
      'Total,,0,3,3,2,-2,' + expected + ',0,FALSE',
      name,
    );
  }
  console.log('Verified recalculated table totals from ExcelTS and ExcelJS without cached results');
} finally {
  await rm(work, { force: true, recursive: true });
}
