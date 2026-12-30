#!/usr/bin/env node
// Compare text and byte chunk input for standalone XLSX part parsers.
// Usage: node test/compare-part-input.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable, Stream } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(`${refPath}/package.json`);
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const workbookXml = `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="東京" sheetId="1" r:id="rId1"/></sheets></workbook>`;
const stringsXml = `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>梅</t></si></sst>`;
const relsXml = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%20one.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.test/東京?a=1&amp;b=2" TargetMode="External"/></Relationships>`;

const inputs = {
  text: (xml) => Readable.from([xml.slice(0, 9), xml.slice(9)]),
  mixed: (xml) => {
    const bytes = Buffer.from(xml);
    return Readable.from([xml.slice(0, 9), bytes.subarray(9, 27), xml.slice(27)]);
  },
  legacy: (xml) => {
    const source = new Stream();
    source.readable = true;
    setImmediate(() => {
      const bytes = Buffer.from(xml);
      source.emit('data', bytes.subarray(0, 9));
      source.emit('data', bytes.subarray(9));
      source.emit('end');
    });
    return source;
  },
};

async function probe(lib, ownerName, makeInput) {
  const owner = new lib[ownerName]();
  const xlsx = owner.xlsx;
  const results = {
    rels: await xlsx.parseRels(makeInput(relsXml)),
    sharedStrings: await xlsx.parseSharedStrings(makeInput(stringsXml)),
    workbook: await xlsx.parseWorkbook(makeInput(workbookXml)),
  };
  assert.equal(results.sharedStrings.values[0], '梅');
  assert.equal(results.workbook.sheets[0].name, '東京');
  assert.equal(results.rels.find((rel) => rel.Id === 'rId1').Target, 'worksheets/sheet%20one.xml');
  assert.equal(
    results.rels.find((rel) => rel.Id === 'rId2').Target,
    'https://example.test/東京?a=1&b=2',
  );
  return results;
}

const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
let count = 0;
for (const ownerName of ['Workbook', 'ModelContainer']) {
  for (const [inputName, makeInput] of Object.entries(inputs)) {
    const reference = await probe(ExcelJS, ownerName, makeInput);
    if (ExcelTS) {
      const actual = await probe(ExcelTS, ownerName, makeInput);
      assert.deepEqual(actual, reference, `${ownerName} ${inputName}`);
    }
    count++;
  }
}
console.log(
  `${referenceOnly ? 'ExcelJS reference' : 'ExcelTS matches ExcelJS'}: ${count} owner/input cases`,
);
