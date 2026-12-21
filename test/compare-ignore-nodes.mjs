// Exercise every ignoreNodes name from the pinned README separately, plus a control.
import { readFile } from 'node:fs/promises';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import sax from 'sax';
import * as ExcelTS from 'excelts';
import { selectionBytes } from './selection-fixture.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');

function sections(bytes) {
  const entries = unzipSync(bytes);
  const parser = sax.parser(true);
  const names = new Set();
  let depth = 0;
  parser.onopentag = ({ name }) => {
    if (depth === 1) names.add(name);
    depth++;
  };
  parser.onclosetag = () => {
    depth--;
  };
  parser.write(strFromU8(entries['xl/worksheets/sheet1.xml'])).close();
  return names;
}
function features(sheet) {
  const rules = sheet.conditionalFormattings.flatMap((group) => group.rules);
  return {
    sheetPr: sheet.properties.tabColor?.argb === 'FF91ABCD',
    dimension: sheet.dimensions.range,
    sheetViews: sheet.views?.[0]?.ySplit === 1,
    sheetFormatPr: sheet.properties.defaultRowHeight === 23,
    cols: sheet.getColumn(1).width === 24,
    sheetData: sheet.getCell('A1').value === 'keep',
    autoFilter: sheet.autoFilter === 'A1:B2',
    mergeCells: sheet.getCell('D1').master.address === 'C1',
    rowBreaks: sheet.rowBreaks?.some((row) => row.id === 3) ?? false,
    hyperlinks: sheet.getCell('A2').hyperlink === 'https://example.org/',
    pageMargins: sheet.pageSetup.margins?.left === 0.42,
    dataValidations: sheet.getCell('B2').dataValidation?.type === 'list',
    pageSetup: sheet.pageSetup.orientation === 'landscape',
    headerFooter: sheet.headerFooter?.oddHeader === '&CSelection',
    printOptions: sheet.pageSetup.horizontalCentered === true,
    picture: sheet.getBackgroundImageId() === 0,
    drawing: sheet.getImages().length === 1,
    sheetProtection: !!sheet.sheetProtection?.sheet,
    tableParts: sheet.getTables().length === 1,
    conditionalFormatting: rules.some((rule) => rule.type === 'dataBar'),
    extLst: rules.some((rule) => rule.type === 'dataBar' && rule.gradient === false),
  };
}
const readme = await readFile(ref.resolve('exceljs/README.md'), 'utf8');
const line = readme.split('\n').find((line) => line.startsWith('| ignoreNodes'));
const documented = new Set([...line.matchAll(/`(.*?)`/g)].map((match) => match[1].trim()));
assert.equal(documented.size, 21);
const data = await selectionBytes();
assert.deepEqual(sections(data), documented, 'fixture coverage before import');

function expectations(ignored, upstream) {
  const absent = new Set();
  if (upstream) absent.add('rowBreaks');
  if (ignored && ignored !== 'dimension') absent.add(ignored);
  if (ignored === 'sheetData') absent.add('hyperlinks');
  if (ignored === 'conditionalFormatting') {
    // ExcelJS reconstructs this data bar from the unskipped Office extension.
    if (upstream) absent.delete(ignored);
    else absent.add('extLst');
  }
  const values = Object.fromEntries([...documented].map((name) => [name, !absent.has(name)]));
  values.dimension =
    ignored === 'sheetData'
      ? upstream
        ? 'D1:D1'
        : 'C1:D1'
      : ignored === 'mergeCells'
        ? 'A1:C6'
        : 'A1:D6';
  // Writers regenerate mandatory containers, default formatting and extension fallbacks.
  absent.delete('sheetData');
  absent.delete('sheetFormatPr');
  if (ignored === 'extLst') absent.delete('extLst');
  if (!upstream) {
    absent.delete('pageMargins');
    absent.delete('pageSetup');
  }
  return { values, xml: new Set([...documented].filter((name) => !absent.has(name))) };
}

for (const [label, Book] of [
  ['ExcelJS', ExcelJS.Workbook],
  ['ExcelTS', ExcelTS.Workbook],
]) {
  for (const name of [undefined, ...documented]) {
    const scenario = label + ' ' + (name ?? 'control');
    const expected = expectations(name, label === 'ExcelJS');
    const workbook = await new Book().xlsx.load(data, { ignoreNodes: name ? [name] : [] });
    // Capture the export before getCell can allocate empty cells or merged handles.
    const saved = await workbook.xlsx.writeBuffer();
    assert.deepEqual(
      features(workbook.getWorksheet()),
      expected.values,
      scenario + ' loaded values',
    );
    assert.deepEqual(sections(saved), expected.xml, scenario + ' exported sections');
    const reopened = await new Book().xlsx.load(saved);
    assert.deepEqual(
      features(reopened.getWorksheet()),
      expected.values,
      scenario + ' reopened values',
    );
  }
}
console.log(
  `Verified all ${documented.size} ignoreNodes options and both controls before and after XLSX re-export`,
);
