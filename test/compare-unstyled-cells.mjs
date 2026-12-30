#!/usr/bin/env node
// Compare missing/zero cell style behavior in formatted rows and columns.
// Usage: node test/compare-unstyled-cells.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const libName = (lib) => (lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');

async function fixture(kind) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Styles');
  if (kind === 'column')
    Object.assign(ws.getColumn(1), { numFmt: 'mm-dd-yy', font: { bold: true } });
  else Object.assign(ws.getRow(1), { numFmt: 'mm-dd-yy', font: { bold: true } });
  ws.getCell('A1').value = 45000;
  ws.getCell('B1').value = 45000;
  if (kind === 'row') ws.getCell('B1').numFmt = 'General';
  ws.getCell('C1').value = { formula: '1+1', result: 45000 };
  if (kind === 'row') ws.getCell('C1').numFmt = 'General';
  return wb.xlsx.writeBuffer();
}

function patchStyle(bytes, styleMode) {
  const files = unzipSync(bytes);
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  const changed = xml.replace(/<c\b([^>]*\br="A1"[^>]*)>/, (tag, attrs) => {
    const noStyle = attrs.replace(/\s+s="[^"]*"/, '');
    if (styleMode === 'omitted') return `<c${noStyle}>`;
    if (styleMode === 'zero') return `<c${noStyle} s="0">`;
    return tag;
  });
  assert.match(xml, /<c\b[^>]*\br="A1"[^>]* s="[1-9]\d*"/);
  if (styleMode !== 'retained') assert.notEqual(changed, xml);
  files['xl/worksheets/sheet1.xml'] = strToU8(changed);
  return zipSync(files, { level: 6 });
}

function inspect(book, kind, label, expectedStyled) {
  const ws = book.getWorksheet('Styles');
  const a1 = ws.getCell('A1');
  if (expectedStyled) assert.equal(a1.value.getTime(), Date.UTC(2023, 2, 15), `${label} A1 date`);
  else assert.equal(a1.value, 45000, `${label} A1 value`);
  assert.equal(
    a1.type,
    expectedStyled ? ExcelJS.ValueType.Date : ExcelJS.ValueType.Number,
    `${label} A1 type`,
  );
  if (expectedStyled) assert.equal(a1.numFmt, 'mm-dd-yy', `${label} A1 format`);
  else assert.equal(a1.numFmt, undefined, `${label} A1 format`);
  assert.equal(Boolean(a1.font?.bold), expectedStyled, `${label} A1 bold`);
  assert.equal(ws.getCell('B1').value, 45000, `${label} B1 control`);
  assert.equal(ws.getCell('C1').result, 45000, `${label} formula cache`);
  assert.equal(ws.getCell('C1').formula, '1+1', `${label} formula`);
  // An untouched cell should still acquire its enclosing style when one exists.
  const added = ws.getCell(kind === 'column' ? 'A2' : 'D1');
  assert.equal(added.value, null, label);
  assert.equal(added.numFmt, 'mm-dd-yy', label);
  assert.equal(added.font.bold, true, label);
}

async function readStream(Library, bytes) {
  const reader = new Library.stream.xlsx.WorkbookReader(Readable.from([bytes]), {
    styles: 'cache',
    sharedStrings: 'cache',
  });
  let inspected;
  for await (const ws of reader)
    for await (const row of ws) {
      if (row.number !== 1) continue;
      const cell = row.getCell(1);
      assert.equal(row.getCell(2).value, 45000);
      assert.equal(row.getCell(3).formula, '1+1');
      assert.equal(row.getCell(3).result, 45000);
      inspected = { value: cell.value, bold: Boolean(cell.font?.bold) };
    }
  assert.ok(inspected);
  return inspected;
}

let documentReads = 0,
  streamingReads = 0,
  secondSaves = 0,
  styleCases = 0;
for (const kind of ['column', 'row']) {
  const original = await fixture(kind);
  for (const styleMode of ['omitted', 'zero', 'retained']) {
    const bytes = patchStyle(original, styleMode);
    const styled = styleMode === 'retained';
    for (const Reader of libraries) {
      const book = await new Reader.Workbook().xlsx.load(bytes);
      inspect(book, kind, `${kind}/${styleMode}/${libName(Reader)} document`, styled);
      documentReads++;
      const saved = await book.xlsx.writeBuffer();
      for (const Final of libraries) {
        inspect(
          await new Final.Workbook().xlsx.load(saved),
          kind,
          `${kind}/${styleMode}/${libName(Reader)} -> ${libName(Final)} second save`,
          styled,
        );
        secondSaves++;
      }
      const a1 = await readStream(Reader, bytes);
      // ExcelJS streaming reads inherit row formatting only.
      const streamStyled = styled || kind === 'row';
      if (streamStyled)
        assert.equal(
          a1.value.getTime(),
          Date.UTC(2023, 2, 15),
          `${kind}/${styleMode}/${libName(Reader)} stream A1 date`,
        );
      else assert.equal(a1.value, 45000, `${kind}/${styleMode}/${libName(Reader)} stream A1 value`);
      assert.equal(a1.bold, streamStyled, `${kind}/${styleMode}/${libName(Reader)} stream A1 bold`);
      streamingReads++;
    }
    styleCases++;
  }
}
console.log(
  `Verified ${styleCases} style cases: ${documentReads} document reads, ${streamingReads} streaming reads, ${secondSaves} second saves (column and row, omitted/zero/retained style).`,
);
