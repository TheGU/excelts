#!/usr/bin/env node
// Compare merged styles through workbook and worksheet model setters.
// Usage: node test/compare-model-merge-styles.mjs /tmp/excelts-reference [--reference]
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
const addresses = ['B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'B4', 'C4', 'D4'];

function make(Library, mode) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Merged');
  sheet.getCell('B2').value = 'master';
  sheet.getCell('B2').style = { font: { bold: true }, alignment: { vertical: 'middle' } };
  if (mode.independent) sheet.mergeCellsWithoutStyle('B2:D4');
  else sheet.mergeCells('B2:D4');
  if (mode.touch) sheet.getCell('C3');
  if (mode.replace)
    sheet.getCell('B2').style = {
      font: { bold: true, italic: true },
      alignment: { horizontal: 'center' },
    };
  if (mode.override) sheet.getCell('C3').style = { font: { underline: true }, numFmt: '0.00' };
  if (mode.independent) {
    sheet.getCell('C3').style = { font: { italic: true } };
  }
  if (mode.unmerge && !mode.independent) sheet.unMergeCells('B2:D4');
  return book;
}

function view(book) {
  const sheet = book.getWorksheet('Merged');
  return Object.fromEntries(
    addresses.map((address) => {
      const cell = sheet.getCell(address);
      return [
        address,
        {
          value: cell.value ?? null,
          bold: cell.font?.bold ?? null,
          italic: cell.font?.italic ?? null,
          underline: cell.font?.underline ?? null,
          horizontal: cell.alignment?.horizontal ?? null,
          vertical: cell.alignment?.vertical ?? null,
          numFmt: cell.numFmt ?? null,
          master: cell.isMerged ? cell.master.address : null,
        },
      ];
    }),
  );
}

function copy(source, Target, kind) {
  const model = kind === 'workbook' ? source.model : source.getWorksheet('Merged').model;
  // ExcelJS's model setter only restores merges when this alternate field is present.
  const tab = kind === 'workbook' ? model.worksheets[0] : model;
  if (tab.merges?.length) tab.mergeCells = tab.merges;
  const target = new Target.Workbook();
  if (kind === 'workbook') target.model = model;
  else target.addWorksheet('Merged').model = model;
  return target;
}

const modes = [
  { touch: false },
  { touch: true },
  { replace: true },
  { touch: true, replace: true },
  { override: true },
  { replace: true, override: true },
  { independent: true },
  { unmerge: true },
  { unmerge: true, replace: true },
];
let copies = 0,
  transfers = 0,
  secondReads = 0,
  setterLosses = 0;
for (const mode of modes) {
  const baseline = make(ExcelJS, mode);
  const expected = view(baseline);
  for (const [sourceName, Source] of libraries) {
    assert.deepEqual(
      view(make(Source, mode)),
      expected,
      `${sourceName} source appearance ${JSON.stringify(mode)}`,
    );
    for (const kind of ['workbook', 'worksheet']) {
      for (const [targetName, Target] of libraries) {
        // Inspect a fresh copy so walking the source cannot allocate any follower.
        const result = copy(make(Source, mode), Target, kind);
        const bytes = targetName === 'ExcelTS' ? await result.xlsx.writeBuffer() : undefined;
        const actual = view(result);
        if (targetName === 'ExcelJS' && !mode.unmerge) {
          const upstream = view(copy(make(ExcelJS, mode), ExcelJS, kind));
          assert.deepEqual(
            actual,
            upstream,
            `${sourceName} -> ExcelJS ${kind} ${JSON.stringify(mode)}`,
          );
          // ExcelJS 4.4.0 skips merge records in its model setter, including its own model.
          assert.notDeepEqual(actual, expected, `${kind}: expected ExcelJS setter loss`);
          setterLosses++;
          continue;
        }
        assert.deepEqual(
          actual,
          expected,
          `${sourceName} -> ${targetName} ${kind} ${JSON.stringify(mode)}`,
        );
        copies++;
        if (bytes) {
          for (const [readerName, Reader] of libraries) {
            const loaded = await new Reader.Workbook().xlsx.load(bytes);
            assert.deepEqual(
              view(loaded),
              expected,
              `${targetName} -> ${readerName} ${kind} ${JSON.stringify(mode)}`,
            );
            transfers++;
            const second = await loaded.xlsx.writeBuffer();
            for (const [nextName, Next] of libraries) {
              assert.deepEqual(
                view(await new Next.Workbook().xlsx.load(second)),
                expected,
                `${readerName} -> ${nextName} second save ${kind} ${JSON.stringify(mode)}`,
              );
              secondReads++;
            }
          }
        }
      }
    }
  }
}
console.log(
  `Verified ${copies} model copies, ${transfers} first reads, ${secondReads} second reads and ${setterLosses} recorded ExcelJS setter losses.`,
);
