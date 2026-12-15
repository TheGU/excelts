import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const thresholds = [
  { type: 'percent', value: 0 },
  { type: 'percent', value: 33 },
  { type: 'percent', value: 67 },
];
const colors = [{ argb: 'FFAA0000' }, { theme: 3, tint: 0.25 }, { argb: 'FF00AA00' }];
const scale = {
  type: 'colorScale',
  cfvo: [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }],
  color: colors,
};
const arrows = {
  type: 'iconSet',
  iconSet: '3Arrows',
  reverse: true,
  showValue: false,
  cfvo: thresholds,
};
const bar = {
  type: 'dataBar',
  color: { argb: 'FF112233' },
  cfvo: [{ type: 'autoMin' }, { type: 'autoMax' }],
  minLength: 10,
  maxLength: 85,
  gradient: false,
  showValue: false,
  border: true,
  axisPosition: 'middle',
  direction: 'rightToLeft',
  negativeBarColorSameAsPositive: true,
  negativeBarBorderColorSameAsPositive: false,
};
test('two and three color scales, icon sets and numeric or formula thresholds round trip', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const pair = {
    type: 'colorScale',
    cfvo: [
      { type: 'num', value: 0 },
      { type: 'formula', value: 'MAX(A1:A8)' },
    ],
    color: colors.slice(0, 2),
  };
  s.addConditionalFormatting({ ref: 'A1:A8', rules: [scale, arrows, pair] });
  const copy = await new Workbook().xlsx.load(await w.xlsx.writeBuffer());
  const rules = copy.getWorksheet().conditionalFormattings[0].rules;
  for (const [i, rule] of [scale, arrows, pair].entries())
    for (const [key, value] of Object.entries(rule)) assert.deepEqual(rules[i][key], value, key);
});
test('data bar extensions and extended icons are scoped to the right sheet and range', async () => {
  const w = new Workbook();
  for (const [i, iconSet] of ['3Stars', '3Triangles', '5Boxes'].entries()) {
    const s = w.addWorksheet();
    s.addConditionalFormatting({
      ref: 'B2:B10',
      rules: [
        { ...bar, minLength: i },
        { type: 'iconSet', iconSet },
      ],
    });
    s.addConditionalFormatting({ ref: 'D2:D10', rules: [{ ...bar, border: false }] });
  }
  const bytes = await w.xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes);
  for (const [i, s] of copy.worksheets.entries()) {
    const rules = s.conditionalFormattings.flatMap((g) => g.rules);
    const icon = rules.find((r) => r.type === 'iconSet');
    assert.equal(icon.iconSet, ['3Stars', '3Triangles', '5Boxes'][i]);
    assert.equal(icon.cfvo.length, i === 2 ? 5 : 3);
    const bars = rules.filter((r) => r.type === 'dataBar');
    assert.equal(bars.length, 2);
    for (const [key, value] of Object.entries({ ...bar, minLength: i }))
      assert.deepEqual(bars[0][key], value, key);
    assert.equal(bars[1].border, false);
  }
});
test('invalid thresholds and mismatched extension ids cannot partially publish a workbook', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  for (const rule of [
    { ...arrows, iconSet: '4Bad' },
    { ...scale, color: colors.slice(1) },
    { ...arrows, cfvo: [...thresholds, { type: 'num', value: 1 }] },
    { ...bar, minLength: 101 },
    { ...bar, direction: 'wrong' },
    { ...bar, cfvo: [{ type: 'num', value: NaN }, { type: 'max' }] },
  ]) {
    assert.throws(() => s.addConditionalFormatting({ ref: 'A1', rules: [rule] }));
  }
  assert.equal(s.conditionalFormattings.length, 0);
  s.addConditionalFormatting({ ref: 'C1:C20', rules: [bar] });
  const bytes = await w.xlsx.writeBuffer();
  await assert.rejects(w.xlsx.load(bytes, { limits: { maxConditionalRules: 1 } }), {
    code: 'LIMIT',
    limit: 'maxConditionalRules',
  });
  await assert.rejects(w.xlsx.load(bytes, { limits: { maxConditionalRanges: 1 } }), {
    code: 'LIMIT',
    limit: 'maxConditionalRanges',
  });
  const parts = unzipSync(bytes),
    path = 'xl/worksheets/sheet1.xml';
  parts[path] = strToU8(
    strFromU8(parts[path]).replace(
      /<x14:id>[^<]+/,
      '<x14:id>{00000000-0000-0000-0000-000000000000}',
    ),
  );
  await assert.rejects(w.xlsx.load(zipSync(parts)));
  assert.equal(w.getWorksheet(), s);
});
