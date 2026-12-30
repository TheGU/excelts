#!/usr/bin/env node
// Compare programs that read a streamed sheet after they left the workbook loop.
// Usage: node test/compare-late-sheets.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { setTimeout as sleep } from 'node:timers/promises';
import { unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const names = ['One', 'Two', 'Three'];
const count = 5000;
const source = new ExcelJS.Workbook();
for (const name of names) {
  const sheet = source.addWorksheet(name);
  for (let n = 1; n <= count; n++) sheet.addRow([name + n, n]);
}
const parts = unzipSync(await source.xlsx.writeBuffer());
// Excel and ExcelJS store the sheets before the shared strings. Other producers do not.
function ordered(sheetsFirst) {
  const rank = ([path]) =>
    path.startsWith('xl/worksheets/')
      ? sheetsFirst
        ? 1
        : 3
      : path === 'xl/sharedStrings.xml'
        ? 2
        : 0;
  const entries = Object.entries(parts).sort((a, b) => rank(a) - rank(b));
  return Buffer.from(zipSync(Object.fromEntries(entries)));
}

async function read(sheet) {
  const seen = [sheet.name, 0, undefined];
  for await (const row of sheet) {
    seen[1]++;
    seen[2] = row.getCell(1).value;
  }
  return seen;
}
// ExcelJS deletes its copy when the loop moves on, sometimes before it is open.
async function collect(reader) {
  const sheets = [];
  for await (const sheet of reader) {
    sheets.push(sheet);
    await sleep(20);
  }
  return sheets;
}
const programs = {
  async 'pick and break'(reader) {
    let chosen;
    for await (const sheet of reader) {
      await sleep(20);
      if (sheet.name !== 'Two') continue;
      chosen = sheet;
      break;
    }
    return [await read(chosen)];
  },
  async 'pick and finish'(reader) {
    const chosen = (await collect(reader)).find((sheet) => sheet.name === 'Two');
    return [await read(chosen)];
  },
  async 'collect, then read in turn'(reader) {
    const sheets = await collect(reader);
    const result = [];
    for (const sheet of sheets) result.push(await read(sheet));
    return result;
  },
  async 'collect, then read together'(reader) {
    const sheets = await collect(reader);
    return Promise.all(sheets.map(read));
  },
  async 'collect, then read by events'(reader) {
    const sheets = await collect(reader);
    const result = [];
    for (const sheet of sheets) {
      const seen = [sheet.name, 0, undefined];
      sheet.on('row', (row) => {
        seen[1]++;
        seen[2] = row.getCell(1).value;
      });
      await sheet.read();
      result.push(seen);
    }
    return result;
  },
};

let verified = 0;
for (const lib of libraries)
  for (const sheetsFirst of [true, false]) {
    const bytes = ordered(sheetsFirst);
    for (const [name, program] of Object.entries(programs)) {
      // ExcelJS reads these sheets straight from the archive. Except after a
      // break, an unread one never ends once the loop has moved on.
      if (lib === ExcelJS && !sheetsFirst && name !== 'pick and break') continue;
      const sheets = name.startsWith('pick') ? ['Two'] : names;
      assert.deepEqual(
        await program(new lib.stream.xlsx.WorkbookReader(Readable.from([bytes]))),
        sheets.map((sheet) => [sheet, count, sheet + count]),
        name,
      );
      verified++;
    }
  }
// A second read differs. ExcelJS finds no rows, ExcelTS says why.
const again = [];
for (const lib of libraries)
  for await (const sheet of new lib.stream.xlsx.WorkbookReader(Readable.from([ordered(true)]))) {
    await read(sheet);
    again.push(await read(sheet).catch((error) => error.message));
    break;
  }
assert.deepEqual(
  again,
  [['One', 0, undefined], 'Worksheet stream is no longer available'].slice(0, libraries.length),
);
console.log('Verified ' + verified + ' reads after the workbook loop and a repeated read');
