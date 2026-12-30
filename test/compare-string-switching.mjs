// Compare streaming shared-string settings at workbook, sheet and row commit time.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const prefix = process.argv.slice(2).find((arg) => arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

async function verify(Writer) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useSharedStrings: false });
  assert.equal(book.useSharedStrings, false);

  const switching = book.addWorksheet('Switch');
  assert.equal(switching.useSharedStrings, false);
  const firstPending = switching.addRow(['shared first', 'same']);
  const secondPending = switching.addRow(['inline second', 'same']);
  switching.useSharedStrings = true;
  assert.equal(switching.useSharedStrings, true);
  firstPending.commit();
  switching.useSharedStrings = false;
  secondPending.commit();
  switching.addRow(['inline third', 'same']).commit();

  // A workbook default change applies to newly created sheets, independently of
  // the already-created sheet's current setting.
  book.useSharedStrings = true;
  assert.equal(book.useSharedStrings, true);
  const inherited = book.addWorksheet('Inherited');
  assert.equal(inherited.useSharedStrings, true);
  assert.equal(switching.useSharedStrings, false);
  switching.addRow(['shared fourth']);
  const fifth = switching.addRow(['shared fifth']);
  switching.useSharedStrings = true;
  fifth.commit();
  inherited.addRow(['inherited shared']).commit();
  inherited.useSharedStrings = false;
  assert.equal(inherited.useSharedStrings, false);
  inherited.addRow(['inherited inline']).commit();

  book.useSharedStrings = false;
  const numbers = book.addWorksheet('Numbers');
  assert.equal(numbers.useSharedStrings, false);
  numbers.addRow([42, 3.5]).commit();

  await book.commit();
  const data = book.stream.read();
  const files = unzipSync(data);
  const xml = (name) => strFromU8(files[`xl/worksheets/sheet${name}.xml`]);
  const switchXml = xml(1);
  for (const [row, shared] of [
    [1, true],
    [2, false],
    [3, false],
    [4, true],
    [5, true],
  ]) {
    const rowXml = switchXml.match(new RegExp(`<row r="${row}"[^>]*>(.*?)</row>`))?.[1];
    assert.ok(rowXml, `Switch row ${row} exists`);
    assert.equal(rowXml.includes('t="s"'), shared, `Switch row ${row} shared flag`);
    assert.equal(
      rowXml.includes('t="str"') || rowXml.includes('inlineStr'),
      !shared,
      `Switch row ${row} inline flag`,
    );
  }
  const inheritedXml = xml(2);
  assert.match(inheritedXml, /t="s"/);
  assert.match(inheritedXml, /t="str"|inlineStr/);
  const sharedStrings = strFromU8(files['xl/sharedStrings.xml']);
  for (const value of ['shared first', 'inherited shared', 'same', 'shared fourth', 'shared fifth'])
    assert.ok(sharedStrings.includes(value));
  for (const value of ['inline second', 'inline third', 'inherited inline'])
    assert.ok(!sharedStrings.includes(value));

  // Number-only shared-string-enabled sheets do not require a shared string part.
  const numberBook = new Writer.stream.xlsx.WorkbookWriter({ useSharedStrings: true });
  const numberSheet = numberBook.addWorksheet('Numbers');
  assert.equal(numberSheet.useSharedStrings, true);
  numberSheet.addRow([42, 3.5]).commit();
  await numberBook.commit();
  const numberData = numberBook.stream.read();
  const numberFiles = unzipSync(numberData);
  const numberXml = strFromU8(numberFiles['xl/worksheets/sheet1.xml']);
  assert.ok(!numberFiles['xl/sharedStrings.xml']);
  assert.ok(!numberXml.includes('t="s"'));

  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(data);
    const sw = copy.getWorksheet('Switch');
    assert.equal(sw.getCell('A1').value, 'shared first');
    assert.equal(sw.getCell('A2').value, 'inline second');
    assert.equal(sw.getCell('B2').value, 'same');
    assert.equal(sw.getCell('A3').value, 'inline third');
    assert.equal(sw.getCell('A4').value, 'shared fourth');
    assert.equal(sw.getCell('A5').value, 'shared fifth');
    const inh = copy.getWorksheet('Inherited');
    assert.equal(inh.getCell('A1').value, 'inherited shared');
    assert.equal(inh.getCell('A2').value, 'inherited inline');
    assert.equal(copy.getWorksheet('Numbers').getCell('A1').value, 42);

    const numberCopy = await new Reader.Workbook().xlsx.load(numberData);
    assert.equal(numberCopy.getWorksheet('Numbers').getCell('A1').value, 42);
  }
}

for (const Writer of libraries) await verify(Writer);
console.log(
  `Verified streaming shared-string switching and reader round trips in ${libraries.length ** 2 * 2} transfers`,
);
