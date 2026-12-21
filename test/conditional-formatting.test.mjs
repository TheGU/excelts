import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const style = {
  font: { bold: true, color: { argb: 'FF112233' } },
  fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFEEEEFF' } },
  border: { top: { style: 'thin' } },
  numFmt: '0.00%',
};
test('rules retain range lists, explicit priorities, formula text and differential styles', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.addConditionalFormatting({
    ref: 'A1:A10 C3',
    rules: [
      { type: 'expression', formulae: ['A1<5'], style, priority: 2 },
      { type: 'cellIs', operator: 'between', formulae: [1, 10], style },
    ],
  });
  sheet.addConditionalFormatting({
    ref: 'D1:XFD1048576',
    rules: [
      { type: 'top10', rank: 5, percent: true, bottom: true },
      { type: 'aboveAverage', aboveAverage: false },
    ],
  });
  assert.equal(sheet.findRow(50000), undefined);
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/styles.xml']);
  assert.match(xml, /<dxfs count="1">/);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  const [first, last] = copy.conditionalFormattings;
  assert.equal(first.ref, 'A1:A10 C3');
  assert.equal(first.rules[0].priority, 2);
  assert.equal(first.rules[1].priority, 3);
  assert.deepEqual(first.rules[0].formulae, ['A1<5']);
  assert.deepEqual(first.rules[1].formulae, ['1', '10']);
  assert.equal(first.rules[0].style.font.bold, true);
  assert.deepEqual(first.rules[1].style.fill, style.fill);
  assert.equal(first.rules[0].style.numFmt, '0.00%');
  assert.deepEqual(first.rules[0].style.border, style.border);
  assert.equal(last.rules[0].rank, 5);
  assert.equal(last.rules[0].bottom, true);
  assert.equal(last.rules[1].aboveAverage, false);
  assert.equal(copy.findRow(50000), undefined);
});
test('conditional formatting removal accepts an index, keep predicate or no argument', () => {
  const sheet = new Workbook().addWorksheet();
  for (const ref of ['A1', 'B2', 'C3'])
    sheet.addConditionalFormatting({ ref, rules: [{ type: 'expression', formulae: ['TRUE'] }] });
  sheet.removeConditionalFormatting(1);
  assert.deepEqual(
    sheet.conditionalFormattings.map((x) => x.ref),
    ['A1', 'C3'],
  );
  sheet.removeConditionalFormatting((x) => x.ref === 'C3');
  assert.deepEqual(
    sheet.conditionalFormattings.map((x) => x.ref),
    ['C3'],
  );
  sheet.removeConditionalFormatting();
  assert.deepEqual(sheet.conditionalFormattings, []);
});
test('text, blank, error and relative date conditions use the first cell of the range', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.addConditionalFormatting({
    ref: 'B2:C3',
    rules: [
      { type: 'containsText', operator: 'containsText', text: 'a"b&c' },
      { type: 'containsText', operator: 'notContainsErrors' },
      { type: 'containsText', operator: 'containsBlanks' },
      { type: 'timePeriod', timePeriod: 'today' },
    ],
  });
  const copy = await new Workbook().xlsx.load(await w.xlsx.writeBuffer());
  const rules = copy.getWorksheet().conditionalFormattings[0].rules;
  assert.equal(rules[0].text, 'a"b&c');
  assert.deepEqual(
    rules.map((r) => r.formulae[0]),
    [
      'NOT(ISERROR(SEARCH("a""b&c",B2)))',
      'NOT(ISERROR(B2))',
      'LEN(TRIM(B2))=0',
      'FLOOR(B2,1)=TODAY()',
    ],
  );
});
test('invalid assignments, dangling styles and rule limits leave the prior workbook intact', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  for (const rule of [
    { type: 'unknown' },
    { type: 'expression', formulae: [] },
    { type: 'cellIs', operator: 'between', formulae: [1] },
    { type: 'top10', rank: -1 },
    { type: 'timePeriod', timePeriod: 'soon' },
  ])
    assert.throws(() => s.addConditionalFormatting({ ref: 'A1', rules: [rule] }));
  assert.equal(s.conditionalFormattings.length, 0);
  s.addConditionalFormatting({
    ref: 'A1',
    rules: [{ type: 'expression', formulae: ['TRUE'], style }, { type: 'aboveAverage' }],
  });
  const bytes = await w.xlsx.writeBuffer();
  await assert.rejects(w.xlsx.load(bytes, { limits: { maxConditionalRules: 1 } }), {
    code: 'LIMIT',
  });
  const parts = unzipSync(bytes),
    path = 'xl/worksheets/sheet1.xml';
  parts[path] = strToU8(strFromU8(parts[path]).replace('dxfId="0"', 'dxfId="11"'));
  await assert.rejects(w.xlsx.load(zipSync(parts)), { code: 'DATA' });
  assert.equal(w.getWorksheet(), s);
});

test('automatic priorities stay in range and skip explicit numbers at the XLSX ceiling', async () => {
  const max = 2147483647;
  for (const [highest, expected] of [
    [max, [2, 4]],
    [max - 1, [2, 4]],
    [max - 2, [max - 1, max]],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet();
    const rule = (priority) => ({ type: 'expression', formulae: ['TRUE'], priority });
    sheet.addConditionalFormatting({ ref: 'A1', rules: [rule(1), rule(), rule(highest)] });
    sheet.addConditionalFormatting({ ref: 'B2', rules: [rule(), rule(3)] });
    const bytes = await book.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    const priorities = [1, expected[0], highest, expected[1], 3];
    assert.deepEqual(
      [...xml.matchAll(/priority="(\d+)"/g)].map((m) => Number(m[1])),
      priorities,
    );
    const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.deepEqual(
      copy.conditionalFormattings.flatMap((group) => group.rules.map((r) => r.priority)),
      priorities,
    );
    assert.equal(sheet.conditionalFormattings[0].rules[1].priority, undefined);
    assert.equal(sheet.conditionalFormattings[1].rules[0].priority, undefined);
  }
});
