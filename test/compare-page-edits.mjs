#!/usr/bin/env node
// Compare editable page setup records with ExcelJS 4.4.0.
// Usage: node test/compare-page-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const margins = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
const initial = {
  orientation: 'portrait',
  paperSize: 9,
  fitToPage: true,
  fitToWidth: 2,
  fitToHeight: 4,
};

function expectPage(sheet, expected, label) {
  for (const [key, value] of Object.entries(expected))
    assert.deepEqual(sheet.pageSetup[key], value, `${label}.${key}`);
}

async function create(Lib, streaming) {
  const book = streaming ? new Lib.stream.xlsx.WorkbookWriter() : new Lib.Workbook();
  const options = { ...initial, margins: { ...margins }, printArea: 'A1:D8', showGridLines: true };
  const created = book.addWorksheet('Created', { pageSetup: options });
  options.orientation = 'landscape';
  options.margins.left = 0.9;
  assert.equal(created.pageSetup.orientation, 'portrait', 'creation options are copied');
  assert.equal(created.pageSetup.margins, options.margins, 'nested margins retain identity');
  assert.equal(created.pageSetup.margins.left, 0.9, 'nested margin edits stay live');

  const sharedMargins = { ...margins };
  const assigned = book.addWorksheet('Assigned');
  const record = {
    orientation: 'landscape',
    fitToPage: false,
    fitToWidth: 6,
    fitToHeight: 3,
    margins: sharedMargins,
    printArea: 'A1:B4',
    showGridLines: false,
  };
  assigned.pageSetup = record;
  assert.equal(assigned.pageSetup, record, 'direct assignment retains identity');
  sharedMargins.left = 1.1;
  assert.equal(assigned.pageSetup.margins.left, 1.1, 'shared margins stay live');
  record.orientation = 'portrait';
  record.printArea = 'A1:C5';

  const committed = book.addWorksheet('Committed');
  const committedSetup = {
    orientation: 'landscape',
    fitToPage: true,
    fitToWidth: 5,
    fitToHeight: 7,
    margins: { ...margins },
    printArea: 'A1:E9',
  };
  committed.pageSetup = committedSetup;
  const sparse = book.addWorksheet('Sparse');
  sparse.pageSetup = { fitToWidth: 3 };
  assert.equal(sparse.pageSetup.fitToPage, undefined);
  assert.equal(sparse.pageSetup.scale, undefined);
  for (const sheet of [created, assigned, committed, sparse]) sheet.addRow([sheet.name]);
  if (streaming) {
    // ExcelJS samples fitToPage at creation, margins and orientation at sheet commit,
    // and printArea at workbook commit.
    committed.commit();
    committedSetup.orientation = 'portrait';
    committedSetup.margins.left = 1.2;
    committedSetup.printArea = 'A1:F10';
    await book.commit();
    return book.stream.read();
  }
  return book.xlsx.writeBuffer();
}

let transfers = 0;
let secondSaves = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await create(Writer, streaming);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const created = loaded.getWorksheet('Created');
      expectPage(
        created,
        {
          orientation: 'portrait',
          paperSize: 9,
          fitToPage: true,
          fitToWidth: 2,
          fitToHeight: 4,
          margins: { ...margins, left: 0.9 },
          printArea: 'A1:D8',
        },
        'created setup',
      );
      assert.equal(Boolean(created.pageSetup.showGridLines), !streaming || Writer === ExcelTS);
      const assigned = loaded.getWorksheet('Assigned');
      expectPage(
        assigned,
        {
          orientation: 'portrait',
          fitToPage: false,
          fitToWidth: 6,
          fitToHeight: 3,
          margins: { ...margins, left: 1.1 },
          printArea: 'A1:C5',
        },
        'assigned setup',
      );
      const committed = loaded.getWorksheet('Committed');
      expectPage(
        committed,
        {
          orientation: 'landscape',
          fitToPage: !streaming,
          fitToWidth: 5,
          fitToHeight: 7,
          margins,
          printArea: streaming ? 'A1:F10' : 'A1:E9',
        },
        'commit capture',
      );

      // Imported sparse records remain editable and survive a second buffered save.
      const sparse = loaded.getWorksheet('Sparse').pageSetup;
      assert.equal(sparse.fitToPage, false);
      assert.equal(sparse.fitToWidth, 3);
      sparse.orientation = 'landscape';
      sparse.margins = { ...margins, left: 1.25 };
      sparse.printArea = 'A1:G11';
      const second = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        const again = (await new Next.Workbook().xlsx.load(second)).getWorksheet('Sparse');
        expectPage(
          again,
          { orientation: 'landscape', margins: { ...margins, left: 1.25 }, printArea: 'A1:G11' },
          'sparse second save',
        );
        secondSaves++;
      }
      transfers++;
    }
  }
}

// Only some settings need a pageSetup element. Without it, the paper of the printer stays.
const hasElement = (bytes) => {
  const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/worksheets/sheet1.xml']);
  return /<pageSetup /.test(xml);
};
const cases = [
  {},
  { fitToPage: true, showGridLines: true, horizontalCentered: true },
  { draft: false, blackAndWhite: false, pageOrder: 'downThenOver', errors: 'displayed' },
  { useFirstPageNumber: true },
  { orientation: 'portrait' },
  { scale: 100 },
  { pageOrder: 'overThenDown' },
  { errors: 'blank' },
  { draft: true },
  { usePrinterDefaults: true },
  { copies: 1 },
];
for (const settings of cases) {
  const label = JSON.stringify(settings);
  const results = [];
  for (const Lib of libraries) {
    const book = new Lib.Workbook();
    book.addWorksheet('Bare').pageSetup = { margins, ...settings };
    const bytes = await book.xlsx.writeBuffer();
    const loaded = await new Lib.Workbook().xlsx.load(bytes);
    const page = loaded.getWorksheet('Bare').pageSetup;
    results.push([
      hasElement(bytes),
      hasElement(await loaded.xlsx.writeBuffer()),
      Object.keys(page).includes('orientation'),
    ]);
  }
  for (const result of results) assert.deepEqual(result, results[0], label);
}
console.log(
  `Verified ${transfers} page setup transfers, ${secondSaves} sparse second saves and ${cases.length} element rules`,
);
