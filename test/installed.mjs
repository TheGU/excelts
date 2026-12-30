// Checks an installed package on this computer, above all files and temporary folders.
//
// Copy this file to an empty folder and run there:
//   npm init -y
//   npm install @thegu/excelts
//   node installed.mjs
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { mkdtemp, open, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelTS, { Workbook, stream } from '@thegu/excelts';

assert.equal(createRequire(import.meta.url)('@thegu/excelts').Workbook, Workbook);

const folder = await mkdtemp(join(tmpdir(), 'check of excelts é '));
// Other programs can use ExcelTS at the same time, so take a temporary folder of our own.
const temporary = await mkdtemp(join(folder, 'temporary '));
for (const name of ['TMPDIR', 'TEMP', 'TMP']) process.env[name] = temporary;
assert.equal(tmpdir(), temporary);
const done = (text) => console.log('ok  ' + text);

try {
  const file = join(folder, 'report.xlsx');
  const book = new ExcelTS.Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.columns = [
    { header: 'Region', key: 'region', width: 14 },
    {
      header: '2026',
      children: [
        { header: 'Q1', key: 'q1' },
        { header: 'Q2', key: 'q2' },
      ],
    },
  ];
  sheet.addRow({ region: 'West', q1: 3, q2: 4 });
  sheet.addRow({ region: 'East', q1: 1, q2: 2 });
  sheet.sortRows('A3:C4', [{ column: 'A' }]);
  await book.xlsx.writeFile(file);
  // Windows refuses to replace a file that somebody still has open.
  for (let i = 0; i < 3; i++) {
    const copy = new Workbook();
    await copy.xlsx.readFile(file);
    assert.equal(copy.getWorksheet('Data').getCell('A3').value, 'East');
    await copy.xlsx.writeFile(file);
  }
  done('write, read and replace an XLSX file');

  const secret = join(folder, 'secret.xlsx');
  await book.xlsx.writeFile(secret, { password: 'pass' });
  await assert.rejects(new Workbook().xlsx.readFile(secret));
  const opened = new Workbook();
  await opened.xlsx.readFile(secret, { password: 'pass' });
  assert.equal(opened.getWorksheet('Data').getCell('B4').value, 3);
  done('a file with a password');

  const csv = join(folder, 'data.csv');
  await book.csv.writeFile(csv);
  const table = await new Workbook().csv.readFile(csv);
  assert.deepEqual(table.getRow(3).values.slice(1), ['East', 1, 2]);
  done('write and read a CSV file');

  // Two open sheets make the writer keep the rows of the second one in a temporary file.
  const large = join(folder, 'large.xlsx');
  const writer = new stream.xlsx.WorkbookWriter({ filename: large, useStyles: true });
  const sheets = [writer.addWorksheet('One'), writer.addWorksheet('Two')];
  const count = 20000;
  for (let row = 1; row <= count; row++)
    for (const target of sheets) target.addRow([row, 'Text ' + row, row / 2]).commit();
  for (const target of sheets) target.commit();
  await writer.commit();
  let rows = 0;
  for await (const part of new stream.xlsx.WorkbookReader(large))
    for await (const row of part) assert.equal(row.getCell(1).value, (rows++ % count) + 1);
  assert.equal(rows, 2 * count);
  done('stream ' + rows + ' rows to a file and back');

  // Leave in the middle of a sheet.
  for await (const part of new stream.xlsx.WorkbookReader(large)) {
    for await (const row of part) if (row.number === 5) break;
    break;
  }
  const abandoned = new Workbook();
  const damaged = join(folder, 'damaged.xlsx');
  const handle = await open(damaged, 'w');
  await handle.write('This is not a workbook');
  await handle.close();
  await assert.rejects(abandoned.xlsx.readFile(damaged));
  await rm(damaged);
  await rm(large);
  done('stop early and reject a damaged file');

  assert.deepEqual(await readdir(temporary), [], 'Temporary files are left');
  done('no temporary file is left');
} finally {
  await rm(folder, { recursive: true, force: true });
}
console.log(`\nExcelTS works here: ${process.platform} ${process.arch}, Node ${process.version}`);
