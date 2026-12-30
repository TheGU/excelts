// Compare normalized named ranges and print areas with reversed A1 corners.
// Usage: node test/compare-name-corners.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const expected = {
  reverse: ["'Data Sheet'!$B$3:$D$6"],
  crossed: ["'Data Sheet'!$F$7:$H$9"],
  printArea: 'B3:D6&&F7:H9',
};

async function write(Library, streaming) {
  const book = streaming ? new Library.stream.xlsx.WorkbookWriter() : new Library.Workbook();
  const sheet = book.addWorksheet('Data Sheet');
  book.definedNames.add("'Data Sheet'!$D$6:$B$3", 'Reverse');
  book.definedNames.add("'Data Sheet'!H7:F9", 'Crossed');
  sheet.pageSetup.printArea = 'D6:B3&&H7:F9';
  if (!streaming) return book.xlsx.writeBuffer();
  await book.commit();
  return book.stream.read();
}

// ExcelJS reads only the first reference when multiple areas share one local name.
function printArea(writer, reader, prior = expected.printArea) {
  return writer === ExcelTS && reader === ExcelJS ? 'B3:D6' : prior;
}

function check(book, area, context) {
  const names = book.definedNames;
  assert.deepEqual(
    names.getRanges('Reverse').ranges,
    expected.reverse,
    `${context} reversed range`,
  );
  assert.deepEqual(names.getRanges('Crossed').ranges, expected.crossed, `${context} crossed range`);
  for (const name of ['Reverse', 'Crossed']) {
    const matrix = names.getMatrix(name);
    const [start, end] = name === 'Reverse' ? ['B3', 'D6'] : ['F7', 'H9'];
    assert.ok(matrix.findCell(`'Data Sheet'!${start}`), `${context} ${name} includes ${start}`);
    assert.ok(matrix.findCell(`'Data Sheet'!${end}`), `${context} ${name} includes ${end}`);
    assert.equal(matrix.findCell("'Data Sheet'!A1"), undefined, `${context} ${name} excludes A1`);
  }
  const sheet = book.getWorksheet('Data Sheet');
  assert.deepEqual(sheet.getCell('C4').names, ['Reverse']);
  assert.deepEqual(sheet.getCell('G8').names, ['Crossed']);
  assert.equal(sheet.pageSetup.printArea, area, `${context} normalized print area`);
}

const label = (library) => (library === ExcelJS ? 'ExcelJS' : 'ExcelTS');
let reads = 0;
let secondReads = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const path = `${label(Writer)} ${streaming ? 'stream' : 'document'} -> ${label(Reader)}`;
      const first = printArea(Writer, Reader);
      check(loaded, first, path);
      reads++;
      const saved = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        const again = await new Next.Workbook().xlsx.load(saved);
        check(again, printArea(Reader, Next, first), `${path} -> ${label(Next)}`);
        secondReads++;
      }
    }
  }
}
console.log(
  `Verified named and print area corners across ${reads} transfers and ${secondReads} second reads`,
);
