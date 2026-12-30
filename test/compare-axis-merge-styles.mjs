#!/usr/bin/env node
// Compare row and column style setters across active merged cells.
// Usage: node test/compare-axis-merge-styles.mjs /tmp/excelts-reference [--reference]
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
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

const cases = [
  { label: 'row 3 bold', range: 'B2:D4', axis: ['row', 3], style: { font: { bold: true } } },
  {
    label: 'column B after master replacement',
    range: 'B2:D4',
    replace: true,
    axis: ['column', 2],
    style: { numFmt: '0.00' },
  },
  {
    label: 'row 2 with only overrides',
    range: 'B2:D4',
    replace: true,
    overrides: ['C2', 'D2'],
    axis: ['row', 2],
    style: { font: { bold: true } },
  },
  {
    label: 'all row 3 followers overridden',
    range: 'B2:D4',
    overrides: ['B3', 'C3', 'D3'],
    axis: ['row', 3],
    style: { font: { bold: true } },
  },
  {
    label: 'independent merge',
    range: 'B2:D4',
    independent: true,
    axis: ['row', 3],
    style: { font: { bold: true } },
  },
  {
    label: 'partial row overrides',
    range: 'B2:D4',
    overrides: ['B3', 'D3'],
    axis: ['row', 3],
    style: { font: { bold: true } },
  },
  {
    label: 'partial column overrides',
    range: 'B2:D4',
    overrides: ['C2', 'C3'],
    axis: ['column', 3],
    style: { numFmt: '0.00' },
  },
  {
    label: 'all column followers overridden',
    range: 'B2:D4',
    overrides: ['C2', 'C3', 'C4'],
    axis: ['column', 3],
    style: { numFmt: '0.00' },
  },
  {
    label: 'top row after master replacement',
    range: 'B2:D4',
    replace: true,
    axis: ['row', 2],
    style: { font: { bold: true } },
  },
  {
    label: 'row 3 without a master value',
    range: 'B2:D4',
    empty: true,
    axis: ['row', 3],
    style: { font: { bold: true } },
  },
  { label: 'vertical merge', range: 'B2:B4', axis: ['row', 3], style: { font: { bold: true } } },
  {
    label: 'horizontal merge',
    range: 'B2:D2',
    axis: ['column', 3],
    style: { font: { bold: true } },
  },
];

function make(Library, scenario) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Merged');
  if (!scenario.empty) sheet.getCell('B2').value = 'master';
  sheet.getCell('B2').style = { font: { italic: true }, numFmt: '0%' };
  if (scenario.independent) sheet.mergeCellsWithoutStyle(scenario.range);
  else sheet.mergeCells(scenario.range);
  if (scenario.replace) sheet.getCell('B2').style = { font: { italic: true, underline: true } };
  for (const address of scenario.overrides ?? [])
    sheet.getCell(address).style = { font: { italic: true }, numFmt: '0.000' };
  const [kind, index] = scenario.axis;
  Object.assign(
    kind === 'row' ? sheet.getRow(index) : sheet.getColumn(index),
    structuredClone(scenario.style),
  );
  return book;
}

const addresses = ['B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'B4', 'C4', 'D4'];

function view(book) {
  const sheet = book.getWorksheet('Merged');
  return Object.fromEntries(
    addresses.map((address) => {
      const cell = sheet.getCell(address);
      return [
        address,
        {
          bold: cell.font?.bold ?? null,
          italic: cell.font?.italic ?? null,
          underline: cell.font?.underline ?? null,
          numFmt: cell.numFmt ?? null,
          master: cell.isMerged ? cell.master.address : null,
        },
      ];
    }),
  );
}

let transfers = 0;
let secondReads = 0;
for (const scenario of cases) {
  const expectedBytes = await make(ExcelJS, scenario).xlsx.writeBuffer();
  const expected = view(await new ExcelJS.Workbook().xlsx.load(expectedBytes));
  for (const [writerName, Writer] of libraries) {
    const source = make(Writer, scenario);
    const bytes = await source.xlsx.writeBuffer();
    assert.deepEqual(
      view(source),
      view(make(ExcelJS, scenario)),
      `${writerName} live: ${scenario.label}`,
    );
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(view(loaded), expected, `${writerName} -> ${readerName}: ${scenario.label}`);
      transfers++;
      const second = await loaded.xlsx.writeBuffer();
      for (const [nextName, Next] of libraries) {
        assert.deepEqual(
          view(await new Next.Workbook().xlsx.load(second)),
          expected,
          `${writerName} -> ${readerName} -> ${nextName}: ${scenario.label}`,
        );
        secondReads++;
      }
    }
  }
}
console.log(
  `Verified ${cases.length} axis cases, ${transfers} first reads and ${secondReads} second reads.`,
);
