// Compare page setup model transfers and XLSX persistence with ExcelJS 4.4.0.
// Usage: node test/compare-model-page-margins.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [
  ['ExcelJS', ExcelJS],
  ['ExcelTS', ExcelTS],
];

const defaultMargins = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
const scenarios = [
  ['omitted margins', { orientation: 'landscape' }],
  [
    'explicit margins',
    {
      orientation: 'portrait',
      margins: { left: 0.2, right: 0.4, top: 0.6, bottom: 0.8, header: 0.1, footer: 0.3 },
    },
  ],
  [
    'fit and paper',
    {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 0,
      fitToHeight: 0,
      firstPageNumber: 4,
      paperSize: 9,
    },
  ],
];

function values(sheet) {
  const setup = sheet.pageSetup;
  const margins = setup.margins ?? defaultMargins;
  return {
    orientation: setup.orientation,
    margins: Object.fromEntries(
      Object.keys(defaultMargins).map((key) => [key, margins[key] ?? defaultMargins[key]]),
    ),
    fitToPage: setup.fitToPage ?? !!(setup.fitToWidth || setup.fitToHeight),
    fitToWidth: setup.fitToWidth ?? 1,
    fitToHeight: setup.fitToHeight ?? 1,
    firstPageNumber: setup.firstPageNumber ?? 1,
    paperSize: setup.paperSize,
  };
}

function expected(settings) {
  return {
    orientation: settings.orientation ?? 'portrait',
    margins: { ...defaultMargins, ...(settings.margins ?? {}) },
    fitToPage: settings.fitToPage ?? !!(settings.fitToWidth || settings.fitToHeight),
    fitToWidth: settings.fitToWidth ?? 1,
    fitToHeight: settings.fitToHeight ?? 1,
    firstPageNumber: settings.firstPageNumber ?? 1,
    paperSize: settings.paperSize,
  };
}

let transfers = 0;
let pairs = 0;
for (const [scenario, settings] of scenarios) {
  for (const [sourceName, Source] of libraries) {
    const source = new Source.Workbook();
    const sheet = source.addWorksheet('Data');
    sheet.pageSetup = structuredClone(settings);
    const stages = [['fresh', structuredClone(source.model)]];
    const sourceBytes = await source.xlsx.writeBuffer();
    stages.push(['just-written', structuredClone(source.model)]);
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(sourceBytes);
      stages.push([`reloaded by ${readerName}`, loaded.model]);
      const want = expected(settings);
      assert.deepEqual(
        values(loaded.getWorksheet('Data')),
        want,
        `${scenario} ${sourceName} -> ${readerName}`,
      );
      // ExcelJS omits margins from XML when none were supplied and exposes null after load.
      if (sourceName === 'ExcelJS' && !settings.margins && readerName === 'ExcelJS')
        assert.equal(loaded.getWorksheet('Data').pageSetup.margins, null);
    }

    for (const [stage, model] of stages) {
      for (const mode of ['worksheet', 'workbook']) {
        const copy = new ExcelTS.Workbook();
        const input = structuredClone(mode === 'worksheet' ? model.worksheets[0] : model);
        if (mode === 'worksheet') copy.addWorksheet('Data').model = input;
        else copy.model = input;
        const original = expected(settings);
        const imported = copy.getWorksheet('Data').pageSetup;
        const sourceSetup = mode === 'worksheet' ? input.pageSetup : input.worksheets[0].pageSetup;
        if (sourceSetup.margins === null) assert.equal(Object.hasOwn(imported, 'margins'), false);
        if (settings.margins) assert.deepEqual(imported.margins, settings.margins);
        assert.deepEqual(
          values(copy.getWorksheet('Data')),
          original,
          `${scenario} ${sourceName} ${stage} ${mode}`,
        );
        const before = structuredClone(sourceSetup);
        imported.margins ??= { ...defaultMargins };
        imported.margins.left = 1.25;
        imported.orientation = 'portrait';
        assert.deepEqual(sourceSetup, before);
        const edited = {
          ...original,
          orientation: 'portrait',
          margins: { ...original.margins, left: 1.25 },
        };
        for (const [writerName, Writer] of libraries) {
          const writer = new Writer.Workbook();
          writer.model = structuredClone(copy.model);
          const bytes = await writer.xlsx.writeBuffer();
          for (const [readerName, Reader] of libraries) {
            const loaded = await new Reader.Workbook().xlsx.load(bytes);
            assert.deepEqual(
              values(loaded.getWorksheet('Data')),
              edited,
              `${scenario} ${sourceName} ${stage} ${mode} ${writerName} -> ${readerName}`,
            );
            const second = await new Reader.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
            assert.deepEqual(
              values(second.getWorksheet('Data')),
              edited,
              `${scenario} ${sourceName} ${stage} ${mode} ${writerName} -> ${readerName} second save`,
            );
            pairs++;
          }
        }
        transfers++;
      }
    }
  }
}
console.log(
  `Verified ${transfers} page setup model transfers and ${pairs} writer/reader pairs with edited second saves.`,
);
