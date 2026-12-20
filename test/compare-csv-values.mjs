#!/usr/bin/env node
// Compare CSV file bytes for public cell values, independently of cell helpers.
// Usage: node test/compare-csv-values.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');

const stamp = new Date('2024-01-02T03:04:05.000Z');
const cases = [
  ['plain', [17, 'plain']],
  ['quoted', ['say, "hi"']],
  ['date', [stamp]],
  ['boolean', [true, false]],
  ['error', [{ error: '#N/A' }]],
  ['hyperlink', [{ text: 'site', hyperlink: 'https://example.test' }]],
  ['rich text', [{ richText: [{ text: 'rich' }, { text: ' text' }] }]],
  [
    'formula caches',
    [
      { formula: '1=1', result: false },
      { formula: '1-1', result: 0 },
      { formula: 'NA()', result: { error: '#N/A' } },
      { formula: 'DATE(2024,1,2)', result: stamp },
    ],
  ],
  [
    'shared formulas',
    [
      { formula: 'A1+1', shareType: 'shared', ref: 'A1:B1' },
      { sharedFormula: 'A1', result: 2 },
    ],
  ],
  ['merged followers', ['leader']],
];

async function probe(lib) {
  const result = {};
  for (const [name, values] of cases) {
    const wb = new lib.Workbook();
    const ws = wb.addWorksheet('Data');
    ws.addRow(structuredClone(values));
    if (name === 'date') ws.getCell('A1').numFmt = 'yyyy-mm-dd hh:mm:ss';
    if (name === 'formula caches') ws.getCell('D1').numFmt = 'yyyy-mm-dd';
    if (name === 'merged followers') ws.mergeCells('A1:B1');
    result[name] = Buffer.from(
      await wb.csv.writeBuffer({ dateUTC: true, dateFormat: 'YYYY-MM-DD[T]HH:mm:ss[Z]' }),
    );
  }
  return result;
}

const reference = await probe(ExcelJS);
const actual = await probe(await import('excelts'));
const expectedReference = {
  plain: '17,plain',
  quoted: '"say, ""hi"""',
  date: '2024-01-02T03:04:05Z',
  boolean: 'true,false',
  error: '#N/A',
  hyperlink: 'https://example.test',
  'rich text': '"{""richText"":[{""text"":""rich""},{""text"":"" text""}]}"',
  'formula caches': `,,[object Object],${stamp}`,
  'shared formulas': ',2',
  'merged followers': 'leader,leader',
};
const expectedExcelTS = {
  ...expectedReference,
  'formula caches': 'false,0,#N/A,2024-01-02T03:04:05Z',
  'merged followers': 'leader',
};
for (const [name, expected] of Object.entries(expectedReference)) {
  assert.deepEqual(reference[name], Buffer.from(expected), `ExcelJS ${name} bytes`);
  assert.deepEqual(actual[name], Buffer.from(expectedExcelTS[name]), `ExcelTS ${name} bytes`);
}
const differences = Object.keys(reference).filter((name) => !reference[name].equals(actual[name]));
console.log(`Checked ${cases.length} CSV value cases. Differences in ${differences.join(' and ')}`);
