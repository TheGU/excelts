// Compare numeric and boolean hyperlink cells across ExcelJS and ExcelTS.
// Usage: node test/compare-scalar-hyperlinks.mjs /tmp/excelts-reference [--reference]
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
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const cases = [
  ['A1', 0, 'n'],
  ['B1', 12.5, 'n'],
  ['C1', false, 'b'],
  ['D1', true, 'b'],
];

async function sourceBytes(useSharedStrings) {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Data');
  for (const [address] of cases) {
    sheet.getCell(address).value = {
      text: `label-${address}`,
      hyperlink: `https://example.test/${address}`,
      tooltip: `tip-${address}`,
    };
  }
  const bytes = await book.xlsx.writeBuffer({ useSharedStrings });
  const files = unzipSync(bytes);
  let xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  for (const [address, value, type] of cases) {
    const cell = new RegExp(`<c r="${address}" t="s"><v>\\d+</v></c>`);
    assert.match(xml, cell, `${address} source string cell`);
    xml = xml.replace(cell, `<c r="${address}" t="${type}"><v>${Number(value)}</v></c>`);
  }
  files['xl/worksheets/sheet1.xml'] = strToU8(xml);
  return zipSync(files);
}

function check(book, Reader, scalars, tooltips, context) {
  const sheet = book.getWorksheet('Data');
  for (const [address, scalar] of cases) {
    const cell = sheet.getCell(address);
    assert.equal(typeof cell.value, 'object', `${context} ${address} hyperlink value`);
    assert.equal(
      cell.value.hyperlink,
      `https://example.test/${address}`,
      `${context} ${address} target`,
    );
    assert.equal(
      cell.value.tooltip,
      tooltips ? `tip-${address}` : undefined,
      `${context} ${address} tooltip`,
    );
    const expected = scalars ? scalar : String(scalar);
    assert.equal(cell.value.text, expected, `${context} ${address} text`);
    assert.equal(typeof cell.value.text, typeof expected, `${context} ${address} text type`);
    assert.equal(
      cell.text,
      Reader === ExcelTS ? String(expected) : expected,
      `${context} ${address} cell.text`,
    );
  }
}

const label = (lib) => (lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');
const links = cases.map(([address, text]) => ({
  text,
  hyperlink: `https://example.test/${address}`,
  tooltip: `tip-${address}`,
}));
for (const lib of libraries) {
  const sheet = new lib.Workbook().addWorksheet('Data');
  for (const [i, link] of links.entries()) {
    const cell = sheet.getCell(1, i + 1);
    cell.value = link;
    assert.equal(
      cell.type,
      lib === ExcelJS && !link.text ? lib.ValueType.String : lib.ValueType.Hyperlink,
    );
  }
}

let directReads = 0;
let reads = 0;
let secondReads = 0;
for (const useSharedStrings of [true, false]) {
  if (ExcelTS) {
    for (const streaming of [true, false]) {
      const book = streaming
        ? new ExcelTS.stream.xlsx.WorkbookWriter({ useSharedStrings })
        : new ExcelTS.Workbook();
      const row = book.addWorksheet('Data').addRow(links);
      if (streaming) {
        row.commit();
        await book.commit();
      }
      const bytes = streaming
        ? book.stream.read()
        : await book.xlsx.writeBuffer({ useSharedStrings });
      for (const Reader of libraries) {
        const copy = await new Reader.Workbook().xlsx.load(bytes);
        check(
          copy,
          Reader,
          true,
          Reader === ExcelTS,
          `direct streaming=${streaming} -> ${label(Reader)}`,
        );
        directReads++;
      }
    }
  }
  const input = await sourceBytes(useSharedStrings);
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(input);
    const path = `${useSharedStrings ? 'shared' : 'inline'} -> ${label(Reader)}`;
    check(loaded, Reader, true, Reader === ExcelTS, path);
    if (ExcelTS) {
      const modelCopy = new ExcelTS.Workbook();
      modelCopy.model = loaded.model;
      check(modelCopy, ExcelTS, true, Reader === ExcelTS, path + ' model');
    }
    reads++;
    const saved = await loaded.xlsx.writeBuffer({ useSharedStrings });
    const files = unzipSync(saved);
    const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
    for (const [address, scalar, type] of cases) {
      if (Reader === ExcelTS) {
        const expectedCell =
          type === 'n'
            ? `<c r="${address}"><v>${Number(scalar)}</v></c>`
            : `<c r="${address}" t="b"><v>${Number(scalar)}</v></c>`;
        assert.ok(xml.includes(expectedCell), `${path} ${address} written cell type and value`);
      } else {
        assert.match(xml, new RegExp(`<c r="${address}" t="s"><v>\\d+</v></c>`));
      }
      assert.match(
        xml,
        new RegExp(`<hyperlink ref="${address}" r:id="rId\\d+"`),
        `${path} ${address} hyperlink XML`,
      );
    }
    for (const Next of libraries) {
      const again = await new Next.Workbook().xlsx.load(saved);
      check(
        again,
        Next,
        Reader === ExcelTS,
        Reader === ExcelTS && Next === ExcelTS,
        `${path} -> ${label(Next)}`,
      );
      secondReads++;
    }
  }
}

console.log(
  `Verified scalar hyperlink cells: ${directReads} direct transfers, ${reads} first reads and ${secondReads} second reads.`,
);
