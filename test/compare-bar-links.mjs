// Compare ExcelJS data bar extension links in document and streaming files.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('excelts'));

const cases = [
  ['omitted', undefined],
  ['true', true],
  ['false', false],
];
function checkRule(rule, name) {
  assert.equal(rule.type, 'dataBar', name);
  assert.deepEqual(
    rule.cfvo,
    [
      { type: 'num', value: 0 },
      { type: 'num', value: 80 },
    ],
    name,
  );
  assert.deepEqual(rule.color, { argb: 'FF00DD66' }, name);
}
function links(bytes) {
  const files = unzipSync(bytes);
  return cases.map((_, i) => {
    const xml = strFromU8(files[`xl/worksheets/sheet${i + 1}.xml`]);
    const id = xml.match(/<x14:id>([^<]+)<\/x14:id>/)?.[1];
    if (!id) {
      assert.match(xml, /<x14:id\s*\/>/);
      assert.doesNotMatch(xml, /<x14:cfRule/);
      return 'empty';
    }
    return xml.includes(`id="${id}"`) ? 'linked' : 'dangling';
  });
}

function checkBars(book) {
  for (const [name] of cases) {
    const [group] = book.getWorksheet(name).conditionalFormattings;
    assert.equal(group.ref, 'A1:A10', name);
    assert.equal(group.rules.length, 1);
    checkRule(group.rules[0], name);
  }
}

const linked = ['linked', 'linked', 'linked'];
let secondSaves = 0;
let dangling = 0;

async function run(Writer, Readers, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  for (const [name, gradient] of cases) {
    const sheet = book.addWorksheet(name);
    for (let i = 1; i <= 10; i++) sheet.getCell(`A${i}`).value = i;
    const rule = {
      type: 'dataBar',
      cfvo: [
        { type: 'num', value: 0 },
        { type: 'num', value: 80 },
      ],
      color: { argb: 'FF00DD66' },
    };
    if (gradient !== undefined) rule.gradient = gradient;
    sheet.addConditionalFormatting({ ref: 'A1:A10', rules: [rule] });
  }
  if (streaming) await book.commit();
  const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
  const source =
    Writer !== ExcelJS
      ? linked
      : streaming
        ? ['empty', 'empty', 'empty']
        : ['linked', 'empty', 'linked'];
  assert.deepEqual(links(bytes), source);
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    checkBars(copy);
    const second = await copy.xlsx.writeBuffer();
    // ExcelJS sometimes retains an ID for a default gradient while dropping
    // the corresponding extension on its second save. This is a broken link.
    const expected =
      Reader !== ExcelJS || (Writer === ExcelJS && streaming)
        ? linked
        : ['dangling', Writer === ExcelJS ? 'linked' : 'dangling', 'linked'];
    assert.deepEqual(links(second), expected);
    for (const Final of Readers) {
      if (Final !== ExcelJS && expected.includes('dangling')) {
        await assert.rejects(new Final.Workbook().xlsx.load(second), { code: 'DATA' });
        dangling++;
      } else {
        checkBars(await new Final.Workbook().xlsx.load(second));
        secondSaves++;
      }
    }
  }
}

for (const Writer of libraries) {
  await run(Writer, libraries, false);
  await run(Writer, libraries, true);
}
console.log(
  `Verified three data bars in ${libraries.length ** 2 * 2} transfers. Second reads passed in ${secondSaves} cases and rejected ${dangling} workbooks with dangling links.`,
);
