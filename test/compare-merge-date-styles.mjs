#!/usr/bin/env node
// Compare automatic date formats on merged followers across XLSX round trips.
// Usage: node test/compare-merge-date-styles.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = [ExcelJS, ...(ExcelTS ? [ExcelTS] : [])];
const label = (lib) => (lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');
const addresses = ['B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'B4', 'C4', 'D4'];
const date = new Date('2024-02-03T04:05:06.000Z');

const cases = [
  { label: 'direct date untouched', kind: 'date' },
  { label: 'unstyled date', kind: 'date', plain: true },
  { label: 'styles disabled', kind: 'date', noStyles: true },
  { label: 'direct date with visited follower', kind: 'date', visit: 'C3' },
  { label: 'cached formula date untouched', kind: 'formula' },
  { label: 'cached formula date with visited follower', kind: 'formula', visit: 'C3' },
  { label: 'replacement master style', kind: 'date', replaceMaster: true },
  { label: 'replacement follower style', kind: 'date', replaceFollower: true },
  { label: 'independent merge', kind: 'date', independent: true },
  { label: 'explicit date format', kind: 'date', explicit: 'yyyy-mm-dd' },
  { label: '1904 calendar', kind: 'date', date1904: true },
  { label: 'formula date in 1904 calendar', kind: 'formula', date1904: true },
];

async function write(Library, scenario, streaming) {
  const options = { useStyles: !scenario.noStyles };
  const book = streaming ? new Library.stream.xlsx.WorkbookWriter(options) : new Library.Workbook();
  if (!streaming) book.properties.date1904 = scenario.date1904 ?? false;
  const sheet = book.addWorksheet('Dates');
  const master = sheet.getCell('B2');
  master.value = scenario.kind === 'formula' ? { formula: 'DATE(2024,2,3)', result: date } : date;
  if (!scenario.plain) master.style = { font: { italic: true } };
  if (scenario.explicit) master.numFmt = scenario.explicit;
  if (scenario.independent) sheet.mergeCellsWithoutStyle('B2:D4');
  else sheet.mergeCells('B2:D4');
  if (scenario.replaceMaster) master.style = { font: { bold: true } };
  if (scenario.replaceFollower) sheet.getCell('C3').style = { font: { underline: true } };
  if (scenario.visit) sheet.getCell(scenario.visit);
  if (!streaming) return book.xlsx.writeBuffer(options);
  sheet.getRow(1).commit();
  sheet.getRow(2).commit();
  sheet.getRow(3).commit();
  await book.commit();
  const bytes = book.stream.read();
  assert.ok(bytes, `${label(Library)} streaming writer produced no archive`);
  return bytes;
}

function view(book) {
  const sheet = book.getWorksheet('Dates');
  return addresses.map((address) => {
    const cell = sheet.getCell(address);
    let value = cell.value ?? null;
    if (value instanceof Date) value = ['Date', value.toISOString()];
    else if (value && typeof value === 'object' && 'formula' in value)
      value = {
        formula: value.formula,
        result: value.result instanceof Date ? value.result.toISOString() : value.result,
      };
    return [
      address,
      cell.numFmt ?? null,
      cell.type,
      cell.font?.bold ?? null,
      cell.font?.italic ?? null,
      cell.font?.underline ?? null,
      cell.isMerged ? cell.master.address : null,
      value,
    ];
  });
}

let transfers = 0;
let secondReads = 0;
const streamCases = cases.filter((s) => !s.independent && !s.date1904);
for (const streaming of [false, true])
  for (const scenario of streaming ? streamCases : cases) {
    const title = (streaming ? 'stream' : 'document') + ' ' + scenario.label;
    const expectedBytes = await write(ExcelJS, scenario, streaming);
    const expected = view(await new ExcelJS.Workbook().xlsx.load(expectedBytes));
    for (const Writer of libraries) {
      const bytes = await write(Writer, scenario, streaming);
      for (const Reader of libraries) {
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        assert.deepEqual(view(loaded), expected, `${label(Writer)} -> ${label(Reader)}: ${title}`);
        transfers++;
        const second = await loaded.xlsx.writeBuffer();
        for (const Next of libraries) {
          assert.deepEqual(
            view(await new Next.Workbook().xlsx.load(second)),
            expected,
            `${label(Writer)} -> ${label(Reader)} -> ${label(Next)}: ${title}`,
          );
          secondReads++;
        }
      }
    }
  }

console.log(
  `Verified ${cases.length} document cases, ${streamCases.length} streaming cases, ${transfers} transfers and ${secondReads} second reads.`,
);
