// Optional local application check. Requires soffice on PATH.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { Workbook, stream } from '@thegu/excelts';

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
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  book.addWorksheet('Rates').addRows([[1], [2], [3], [4], [5]]);
  sheet.addRow(['Units', 'Total', 'Running', 'Rate']);
  // No formula has a result, so every number comes from the application.
  for (const [i, units] of [30, 10, 40, 20].entries()) {
    sheet.getCell(i + 2, 1).value = units;
    sheet.getCell(i + 2, 3).value = { formula: `SUM(A$2:A${i + 2})` };
    sheet.getCell(i + 2, 4).value = { formula: `Rates!A${i + 2}` };
  }
  sheet.fillFormula('B2:B5', 'A2*Rates!$A$2');
  sheet.sortRows('A2:D5', 'A');
  files.push(join(work, 'sorted.xlsx'));
  await book.xlsx.writeFile(files.at(-1));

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
  const csv = await readFile(join(work, 'sorted.csv'), 'utf8');
  assert.deepEqual(
    csv.trimEnd().split(/\r?\n/),
    ['Units,Total,Running,Rate', '10,20,10,3', '20,40,30,5', '30,60,60,2', '40,80,100,4'],
    'sorted',
  );
  console.log(
    version,
    'verified merged titles, uncached shared formulas, named totals and sorted rows',
  );
} finally {
  await rm(work, { recursive: true, force: true });
}
