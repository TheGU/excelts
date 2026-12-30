// Compare object labels on hyperlink cells across ExcelJS and ExcelTS.
// Usage: node test/compare-object-hyperlinks.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const readers = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const cases = [
  { address: 'A1', kind: 'date', serial: 45292.5, label: new Date(Date.UTC(2024, 0, 1, 12)) },
  { address: 'B1', kind: 'date', serial: 43831.5, label: new Date(Date.UTC(2020, 0, 1, 12)) },
  { address: 'C1', kind: 'runs', label: { richText: [{ text: 'rich ' }, { text: 'label' }] } },
  { address: 'D1', kind: 'error', label: { error: '#DIV/0!' } },
];
const target = (address) => `https://example.test/${address}`;
const tooltip = (address) => `tip-${address}`;

async function inputBytes(use1904) {
  const book = new ExcelJS.Workbook();
  book.properties.date1904 = use1904;
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').numFmt = 'yyyy-mm-dd hh:mm';
  sheet.getCell('B1').numFmt = 'yyyy-mm-dd hh:mm';
  for (const item of cases)
    sheet.getCell(item.address).value = {
      text: `placeholder-${item.address}`,
      hyperlink: target(item.address),
      tooltip: tooltip(item.address),
    };
  const files = unzipSync(await book.xlsx.writeBuffer());
  let xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  const replaceCell = (address, replacement) => {
    const cell = new RegExp(`<c r="${address}"[^>]*>[\\s\\S]*?<\\/c>`);
    assert.match(xml, cell, `${address} source cell`);
    xml = xml.replace(cell, replacement);
  };
  for (const { kind, address, serial } of cases) {
    if (kind === 'date')
      replaceCell(
        address,
        `<c r="${address}" s="1" t="n"><v>${serial - (use1904 ? 1462 : 0)}</v></c>`,
      );
  }
  replaceCell('C1', '<c r="C1" t="inlineStr"><is><r><t>rich </t></r><r><t>label</t></r></is></c>');
  replaceCell('D1', '<c r="D1" t="e"><v>#DIV/0!</v></c>');
  files['xl/worksheets/sheet1.xml'] = strToU8(xml);
  return zipSync(files);
}

function check(book, Reader, preserved, tooltipPreserved, context) {
  const sheet = book.getWorksheet('Data');
  for (const item of cases) {
    const value = sheet.getCell(item.address).value;
    assert.equal(typeof value, 'object', `${context} ${item.address} hyperlink object`);
    assert.equal(value.hyperlink, target(item.address), `${context} ${item.address} target`);
    assert.equal(
      value.tooltip,
      tooltipPreserved ? tooltip(item.address) : undefined,
      `${context} tooltip`,
    );
    const expected = preserved || item.kind === 'runs' ? item.label : String(item.label);
    assert.deepEqual(value.text, expected, `${context} ${item.address} label`);
    if (Reader === ExcelTS)
      assert.equal(
        sheet.getCell(item.address).text,
        item.kind === 'runs'
          ? 'rich label'
          : preserved && item.kind === 'error'
            ? item.label.error
            : String(expected),
      );
  }
}

const name = (lib) => (lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');
let firstReads = 0;
let secondReads = 0;
let directReads = 0;
for (const use1904 of [false, true]) {
  const input = await inputBytes(use1904);
  for (const Reader of readers) {
    const loaded = await new Reader.Workbook().xlsx.load(input);
    const context = `1904=${use1904} -> ${name(Reader)}`;
    check(loaded, Reader, true, Reader === ExcelTS, context);
    if (ExcelTS) {
      const modelCopy = new ExcelTS.Workbook();
      modelCopy.model = loaded.model;
      check(modelCopy, ExcelTS, true, Reader === ExcelTS, context + ' model');
    }
    firstReads++;
    const saved = await loaded.xlsx.writeBuffer();
    for (const Next of readers) {
      const again = await new Next.Workbook().xlsx.load(saved);
      check(
        again,
        Next,
        Reader === ExcelTS,
        Reader === ExcelTS && Next === ExcelTS,
        `${context} -> ${name(Next)}`,
      );
      secondReads++;
    }
    const xml = strFromU8(unzipSync(saved)['xl/worksheets/sheet1.xml']);
    assert.match(xml, /<hyperlink ref="A1" r:id="rId\d+"/);
    assert.match(xml, /<hyperlink ref="C1" r:id="rId\d+"/);
  }
}

if (ExcelTS) {
  for (const useSharedStrings of [false, true])
    for (const date1904 of [false, true]) {
      const writer = new ExcelTS.stream.xlsx.WorkbookWriter({ useStyles: true, useSharedStrings });
      writer.properties.date1904 = date1904;
      const sheet = writer.addWorksheet('Data');
      const row = sheet.addRow(
        cases.map(({ address, label }) => ({
          text: label,
          hyperlink: target(address),
          tooltip: tooltip(address),
        })),
      );
      row.getCell(1).numFmt = row.getCell(2).numFmt = 'yyyy-mm-dd hh:mm';
      row.commit();
      await writer.commit();
      const bytes = writer.stream.read();
      for (const Reader of readers) {
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        check(loaded, Reader, true, Reader === ExcelTS, `streaming -> ${name(Reader)}`);
        directReads++;
      }
    }
}
console.log(
  `Verified object hyperlink labels: ${directReads} streaming reads, ${firstReads} first reads and ${secondReads} second reads.`,
);
