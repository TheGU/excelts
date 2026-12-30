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
  ['vertical merge', []],
  ['blank merge', []],
  ['separate merges', ['a']],
  ['leading gap', []],
  ['skip gaps', []],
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
    const options = {};
    if (name === 'vertical merge') {
      ws.getCell('C4').value = false;
      ws.mergeCells('C4:C6');
    }
    if (name === 'blank merge') {
      ws.mergeCells('B2:D3');
      options.map = (value, i) => value ?? 'blank' + i;
    }
    if (name === 'separate merges') {
      ws.getCell('C2').value = 0;
      ws.mergeCells('C2:D3');
      ws.mergeCells('A1:B2');
    }
    if (name === 'leading gap' || name === 'skip gaps') {
      ws.getCell('A4').value = 1;
      ws.getCell('A7').value = 2;
      options.includeEmptyRows = name !== 'skip gaps';
    }
    result[name] = Buffer.from(
      await wb.csv.writeBuffer({
        ...options,
        dateUTC: true,
        dateFormat: 'YYYY-MM-DD[T]HH:mm:ss[Z]',
      }),
    );
  }
  return result;
}

const reference = await probe(ExcelJS);
const actual = await probe(await import('@thegu/excelts'));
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
  'vertical merge': '\n\n,,false\n,,false\n,,false',
  'blank merge': ',,blank2,blank3\n,blank1,blank2,blank3',
  'separate merges': 'a,a\na,a,0,0\n,,0,0',
  'leading gap': '\n\n1\n\n\n2',
  'skip gaps': '1\n2',
};
const expectedExcelTS = {
  ...expectedReference,
  'formula caches': 'false,0,#N/A,2024-01-02T03:04:05Z',
  // ExcelTS writes the text of the runs, as spreadsheet applications do.
  'rich text': 'rich text',
  // ExcelTS keeps every blank row before the first data row.
  'vertical merge': '\n\n\n,,false\n,,false\n,,false',
  'blank merge': '\n,,blank2,blank3\n,blank1,blank2,blank3',
  'leading gap': '\n\n\n1\n\n\n2',
};
for (const [name, expected] of Object.entries(expectedReference)) {
  assert.deepEqual(reference[name], Buffer.from(expected), `ExcelJS ${name} bytes`);
  assert.deepEqual(actual[name], Buffer.from(expectedExcelTS[name]), `ExcelTS ${name} bytes`);
}
const differences = Object.keys(reference).filter((name) => !reference[name].equals(actual[name]));
console.log(`Checked ${cases.length} CSV value cases. Differences in ${differences.join(' and ')}`);
