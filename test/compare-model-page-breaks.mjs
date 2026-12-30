// Compare page break model transfers and XLSX persistence with ExcelJS 4.4.0.
// Usage: node test/compare-model-page-breaks.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [
  ['ExcelJS', ExcelJS],
  ['ExcelTS', ExcelTS],
];

const scenarios = [
  ['default', [], {}, 0, 16383],
  ['left only', [3], { min: 2 }, 2, 16383],
  ['bounded', [3, 8], { min: 2, max: 7 }, 2, 7],
];

function xmlBreaks(bytes) {
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  const section = xml.match(/<rowBreaks\b[^>]*>(.*?)<\/rowBreaks>/)?.[0] ?? '';
  return [...section.matchAll(/<brk\b([^>]*)\/?\s*>/g)].map(([, attrs]) =>
    Object.fromEntries(
      [...attrs.matchAll(/(\w+)="([^"]*)"/g)].map(([, key, value]) => [key, Number(value)]),
    ),
  );
}

let transfers = 0;
for (const [scenario, args, overrides, min, max] of scenarios) {
  const expected = [{ id: 4, min, max, man: 1 }];
  const upstream = [{ id: 4, max: 16838, man: 1, ...overrides }];
  for (const [sourceName, Source] of libraries) {
    const source = new Source.Workbook();
    const sheet = source.addWorksheet('Data');
    sheet.getRow(4).addPageBreak(...args);
    const original = Source === ExcelJS ? upstream : expected;
    const label = `${scenario} ${sourceName}`;
    assert.deepEqual(sheet.rowBreaks, original, label);
    const sourceBytes = await source.xlsx.writeBuffer();
    assert.deepEqual(xmlBreaks(sourceBytes), original, label);
    const direct = await new ExcelTS.Workbook().xlsx.load(sourceBytes);
    assert.deepEqual(direct.getWorksheet('Data').rowBreaks, expected, label);
    // ExcelJS writes breaks but drops them in its XLSX reader.
    const reference = await new ExcelJS.Workbook().xlsx.load(sourceBytes);
    assert.deepEqual(reference.getWorksheet('Data').rowBreaks, [], label);

    for (const mode of ['worksheet', 'workbook']) {
      const copy = new ExcelTS.Workbook();
      const input = structuredClone(mode === 'worksheet' ? sheet.model : source.model);
      if (mode === 'worksheet') copy.addWorksheet('Data').model = input;
      else copy.model = input;
      const records = mode === 'worksheet' ? input.rowBreaks : input.worksheets[0].rowBreaks;
      assert.deepEqual(records, original, `${label} ${mode} source`);
      records[0].max = 5;
      assert.deepEqual(copy.getWorksheet('Data').rowBreaks, expected, `${label} ${mode}`);
      const bytes = await copy.xlsx.writeBuffer();
      assert.deepEqual(xmlBreaks(bytes), expected, `${label} ${mode} XML`);
      const loaded = await new ExcelTS.Workbook().xlsx.load(bytes);
      assert.deepEqual(loaded.getWorksheet('Data').rowBreaks, expected, `${label} ${mode} reload`);
      const second = await new ExcelTS.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
      assert.deepEqual(
        second.getWorksheet('Data').rowBreaks,
        expected,
        `${label} ${mode} second save`,
      );
      transfers++;
    }
  }
}
console.log(
  `Verified ${transfers} row break model transfers and second saves, plus six source files in both readers`,
);
