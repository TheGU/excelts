#!/usr/bin/env node
// Compare implicit row and column styles across merged cells in document XLSX.
// Usage: node test/compare-implicit-merge-styles.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('excelts')).default;
const libraries = [ExcelJS, ...(ExcelTS ? [ExcelTS] : [])];

function name(library) {
  return library === ExcelJS ? 'ExcelJS' : 'ExcelTS';
}

function make(Writer, { method, unmerge, visit, overrides }) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Styles');
  sheet.getColumn(3).numFmt = '0.00';
  sheet.getRow(4).font = { bold: true };
  sheet.getCell('B2').value = 'label';
  sheet.getCell('B2').font = { italic: true };
  sheet[method]('B2:D4');
  if (visit) sheet.getCell('C3');
  if (overrides) {
    sheet.getCell('C3').numFmt = '0.000';
    sheet.getCell('D4').font = { underline: true };
  }
  if (unmerge) sheet.unMergeCells('B2:D4');
  return book;
}

function xmlStyled(bytes) {
  const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/worksheets/sheet1.xml']);
  return [...xml.matchAll(/<c\b([^>]*\br="([A-Z]+\d+)"[^>]*)>/g)]
    .filter((m) => /\bs="[1-9]\d*"/.test(m[1]))
    .map((m) => m[2]);
}

function selectedStyles(book) {
  const sheet = book.getWorksheet('Styles');
  const addresses = ['B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'B4', 'C4', 'D4'];
  return Object.fromEntries(
    addresses.map((address) => {
      const cell = sheet.getCell(address);
      return [
        address,
        {
          numFmt: cell.numFmt,
          bold: cell.font?.bold,
          italic: cell.font?.italic,
          underline: cell.font?.underline,
          value: cell.value ?? null,
        },
      ];
    }),
  );
}

const configurations = [];
for (const method of ['mergeCells', 'mergeCellsWithoutStyle'])
  for (const unmerge of [false, true])
    for (const visit of [false, true])
      for (const overrides of [false, true])
        configurations.push({ method, unmerge, visit, overrides });

let transfers = 0,
  secondReads = 0;
for (const options of configurations) {
  const referenceBytes = await make(ExcelJS, options).xlsx.writeBuffer();
  const referenceAddresses = xmlStyled(referenceBytes);
  const referenceView = selectedStyles(await new ExcelJS.Workbook().xlsx.load(referenceBytes));
  const referenceSecondBytes = await (
    await new ExcelJS.Workbook().xlsx.load(referenceBytes)
  ).xlsx.writeBuffer();
  const referenceSecondAddresses = xmlStyled(referenceSecondBytes);
  const referenceSecondView = selectedStyles(
    await new ExcelJS.Workbook().xlsx.load(referenceSecondBytes),
  );
  for (const Writer of libraries) {
    const bytes = await make(Writer, options).xlsx.writeBuffer();
    assert.deepEqual(
      xmlStyled(bytes),
      referenceAddresses,
      `${name(Writer)} XML addresses ${JSON.stringify(options)}`,
    );
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(
        selectedStyles(loaded),
        referenceView,
        `${name(Reader)} read ${JSON.stringify(options)}`,
      );
      const second = await loaded.xlsx.writeBuffer();
      assert.deepEqual(
        xmlStyled(second),
        referenceSecondAddresses,
        `${name(Reader)} second XML ${JSON.stringify(options)}`,
      );
      for (const Next of libraries) {
        assert.deepEqual(
          selectedStyles(await new Next.Workbook().xlsx.load(second)),
          referenceSecondView,
          `${name(Next)} second read ${JSON.stringify(options)}`,
        );
        secondReads++;
      }
      transfers++;
    }
  }
}

// Streaming writer is observed independently: it commits rows before the complete
// rectangle is available, so record its output without weakening document assertions.
async function streamObservation(Writer, method) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = book.addWorksheet('Styles');
  sheet.getColumn(3).numFmt = '0.00';
  sheet.getRow(4).font = { bold: true };
  sheet.getCell('B2').value = 'label';
  sheet.getCell('B2').font = { italic: true };
  if (typeof sheet[method] !== 'function') {
    await book.commit();
    return 'method unavailable';
  }
  sheet[method]('B2:D4');
  for (let n = 1; n <= 4; n++) sheet.getRow(n).commit();
  await book.commit();
  return xmlStyled(book.stream.read());
}
const stream = [];
for (const Writer of libraries)
  for (const method of ['mergeCells', 'mergeCellsWithoutStyle'])
    stream.push(
      `${name(Writer)}/${method}: ${JSON.stringify(await streamObservation(Writer, method))}`,
    );
console.log(
  `Verified ${configurations.length} document configurations, ${transfers} transfers and ${secondReads} second reads.`,
);
console.log(`Streaming observations (separate): ${stream.join('; ')}`);
