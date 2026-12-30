#!/usr/bin/env node
// Paired behavior probes for low-level XLSX part parsers.
// Usage: node test/compare-parts.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(`${refPath}/package.json`);
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const workbookXml = `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="1"/></bookViews><workbookPr date1904="1"/><sheets><sheet name="Visible" sheetId="1" r:id="rId1"/><sheet name="Hidden" sheetId="2" state="hidden" r:id="rId2"/></sheets><definedNames><definedName name="Named">Visible!$A$1</definedName></definedNames></workbook>`;
const stringsXml = `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2"><si><t>plain</t></si><si><r><t>Rich </t></r><r><rPr><b/></rPr><t>text</t></r></si></sst>`;
const relsXml = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.test/path?q=1&amp;x=2" TargetMode="External"/></Relationships>`;

function chunks(xml) {
  const bytes = Buffer.from(xml);
  return Readable.from([bytes.subarray(0, 17), bytes.subarray(17, 53), bytes.subarray(53)]);
}
async function probe(lib) {
  const xlsx = new lib.Workbook().xlsx;
  return {
    workbook: await xlsx.parseWorkbook(chunks(workbookXml)),
    sharedStrings: await xlsx.parseSharedStrings(chunks(stringsXml)),
    rels: await xlsx.parseRels(chunks(relsXml)),
  };
}

const reference = await probe(ExcelJS);
if (referenceOnly) console.log(JSON.stringify(reference, null, 2));
if (!referenceOnly) {
  const actual = await probe(await import('@thegu/excelts'));
  assert.deepEqual(actual, reference);
  console.log('ExcelTS workbook, shared string, and relationship part parsers match ExcelJS');
}
