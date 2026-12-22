// Optional local application check. Requires soffice on PATH.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { Workbook, stream } from 'excelts';

const work = await mkdtemp(join(tmpdir(), 'excelts-grid-'));
try {
  const files = [];
  for (const kind of ['document', 'stream']) {
    const filename = join(work, kind + '.xlsx');
    const book =
      kind === 'document' ? new Workbook() : new stream.xlsx.WorkbookWriter({ filename });
    const sheet = book.addWorksheet('Report');
    sheet.mergeCells('C1:B1');
    sheet.getCell('B1').value = 'Sales';
    sheet.getCell('D1').value = 'Units';
    sheet.getRow(1).splice(1, 1);
    for (let row = 2; row <= 5; row++) sheet.getCell(row, 1).value = row;
    sheet.fillFormula('B5:B2', 'A2*2');
    sheet.getCell('A6').value = 100;
    const matrix = book.definedNames.getMatrix('Revenue');
    matrix.addCell('Report!A2:A5');
    matrix.findRowCell(
      [],
      { sheetName: 'Report', row: '6', col: '1', address: 'A6', $col$row: '$A$6' },
      true,
    );
    sheet.getCell('B6').value = { formula: 'SUM(Revenue)' };
    if (kind === 'document') await book.xlsx.writeFile(filename);
    else await book.commit();
    files.push(filename);
  }
  const options = {
    env: { ...process.env, LC_ALL: 'C.UTF-8', XDG_CACHE_HOME: work },
    timeout: 180000,
    encoding: 'utf8',
  };
  const profile = '-env:UserInstallation=' + pathToFileURL(join(work, 'profile')).href;
  const version = execFileSync('soffice', [profile, '--version'], options).trim();
  execFileSync(
    'soffice',
    [profile, '--headless', '--convert-to', 'csv', '--outdir', work, ...files],
    options,
  );
  for (const kind of ['document', 'stream']) {
    const csv = await readFile(join(work, kind + '.csv'), 'utf8');
    assert.deepEqual(
      csv.trimEnd().split(/\r?\n/),
      ['Sales,,Units', '2,4,', '3,6,', '4,8,', '5,10,', '100,14,'],
      kind,
    );
  }
  console.log(
    version,
    'verified merged titles, uncached shared formulas and named totals in both writers',
  );
} finally {
  await rm(work, { recursive: true, force: true });
}
