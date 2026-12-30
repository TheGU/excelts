// Compare streaming worksheet conditional formatting and relationship IDs.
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
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const group = (ref, formula, priority) => ({
  ref,
  rules: [{ type: 'expression', formulae: [formula], priority }],
});

async function verify(Writer, Readers) {
  const book = new Writer.stream.xlsx.WorkbookWriter({
    useSharedStrings: false,
    useStyles: false,
  });
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  assert.equal(first.rId, undefined, 'relationship ID is not assigned at sheet creation');
  assert.equal(second.rId, undefined, 'relationship ID is not assigned at sheet creation');

  first.addConditionalFormatting(group('A1', 'A1>0'));
  first.addConditionalFormatting(group('B1', 'B1>1'));
  assert.equal(first.conditionalFormatting.length, 2);
  first.removeConditionalFormatting(0);
  assert.equal(first.conditionalFormatting.length, 1);
  assert.equal(first.conditionalFormatting[0].ref, 'B1');
  first.addConditionalFormatting(group('C1', 'C1>2'));
  first.removeConditionalFormatting((item) => item.ref === 'C1');
  assert.equal(first.conditionalFormatting.length, 1);
  assert.equal(first.conditionalFormatting[0].ref, 'C1');
  first.addConditionalFormatting(group('D1', 'D1>3'));

  second.addConditionalFormatting(group('E1', 'E1>4'));
  assert.deepEqual(
    first.conditionalFormatting.flatMap((item) => item.rules.map((rule) => rule.priority)),
    [undefined, undefined],
    'streaming priorities are assigned when the sheet commits',
  );
  first.addRow([1, 'inline value']).commit();
  second.addRow([2]).commit();
  first.commit();
  second.commit();
  assert.deepEqual(
    first.conditionalFormatting.flatMap((g) => g.rules.map((r) => r.priority)),
    [1, 2],
  );
  first.removeConditionalFormatting();
  assert.deepEqual(first.conditionalFormatting, []);
  assert.equal(first.rId, undefined, 'sheet commit does not assign workbook relationship IDs');
  await book.commit();
  assert.equal(first.rId, 'rId3');
  assert.equal(second.rId, 'rId4');

  const bytes = book.stream.read();
  const files = unzipSync(bytes);
  const xml = (path) => strFromU8(files[path]);
  const workbook = xml('xl/workbook.xml');
  assert.match(workbook, /<sheet[^>]*name="First"[^>]*r:id="rId3"/);
  assert.match(workbook, /<sheet[^>]*name="Second"[^>]*r:id="rId4"/);
  const rels = xml('xl/_rels/workbook.xml.rels');
  assert.match(rels, /Id="rId3"[^>]*Target="worksheets\/sheet1.xml"/);
  assert.match(rels, /Id="rId4"[^>]*Target="worksheets\/sheet2.xml"/);
  const firstXml = xml('xl/worksheets/sheet1.xml');
  assert.equal((firstXml.match(/<conditionalFormatting\b/g) ?? []).length, 2);
  assert.match(
    firstXml,
    /<cfRule(?=[^>]*type="expression")(?=[^>]*priority="1")[^>]*><formula>C1&gt;2<\/formula>/,
  );
  assert.match(
    firstXml,
    /<cfRule(?=[^>]*type="expression")(?=[^>]*priority="2")[^>]*><formula>D1&gt;3<\/formula>/,
  );
  assert.doesNotMatch(firstXml, /A1&gt;0|B1&gt;1/);

  const inline = firstXml.includes('inlineStr') || firstXml.includes('t="str"');
  assert.equal(inline, true);

  const unused = new Writer.stream.xlsx.WorkbookWriter({ useSharedStrings: true });
  const unusedSheet = unused.addWorksheet('Unused');
  const unusedSecond = unused.addWorksheet('Second');
  unusedSheet.addRow([7]).commit();
  unusedSecond.addRow([8]).commit();
  await unused.commit();
  const unusedBytes = unused.stream.read();
  const unusedFiles = unzipSync(unusedBytes);
  assert.ok(!unusedFiles['xl/sharedStrings.xml']);
  assert.equal(
    unusedSheet.rId,
    'rId3',
    'requested but unused strings do not take a relationship ID',
  );

  assert.equal(unusedSecond.rId, 'rId4');
  const shared = new Writer.stream.xlsx.WorkbookWriter({ useSharedStrings: true });
  const sharedSheet = shared.addWorksheet('Shared');
  const sharedSecond = shared.addWorksheet('Second');
  sharedSheet.addRow(['shared output']).commit();
  sharedSecond.addRow([8]).commit();
  await shared.commit();
  const sharedBytes = shared.stream.read();
  const sharedFiles = unzipSync(sharedBytes);
  assert.match(strFromU8(sharedFiles['xl/worksheets/sheet1.xml']), /t="s"/);
  assert.match(strFromU8(sharedFiles['xl/sharedStrings.xml']), /shared output/);
  assert.equal(sharedSheet.rId, 'rId4', 'an emitted shared-string part shifts worksheet IDs');

  assert.equal(sharedSecond.rId, 'rId5');
  for (const Reader of Readers) {
    const numeric = await new Reader.Workbook().xlsx.load(unusedBytes);
    assert.equal(numeric.getWorksheet('Unused').getCell('A1').value, 7);
    const text = await new Reader.Workbook().xlsx.load(sharedBytes);
    assert.equal(text.getWorksheet('Shared').getCell('A1').value, 'shared output');
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const rules = copy.getWorksheet('First').conditionalFormattings;
    assert.deepEqual(
      rules.map((item) => item.ref),
      ['C1', 'D1'],
    );
    assert.deepEqual(
      rules.flatMap((item) => item.rules.map((rule) => rule.priority)),
      [1, 2],
    );
    assert.equal(copy.getWorksheet('Second').conditionalFormattings[0].ref, 'E1');
    assert.equal(copy.getWorksheet('First').getCell('A1').value, 1);
    assert.equal(copy.getWorksheet('First').getCell('B1').value, 'inline value');
  }
}

for (const Writer of libraries) await verify(Writer, libraries);
console.log(
  `Verified streaming worksheet fields and ${3 * libraries.length ** 2} writer-reader transfers`,
);
