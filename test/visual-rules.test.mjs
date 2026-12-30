import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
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
test('invalid thresholds roll back and a mismatched extension id leaves the standard bar', async () => {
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
  assert.equal(w.getWorksheet(), s);
  const [group] = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet()
    .conditionalFormattings;
  assert.equal(group.ref, 'C1:C20');
  assert.deepEqual(group.rules[0].cfvo, [{ type: 'min' }, { type: 'max' }]);
});

const barColors = {
  borderColor: { argb: 'FF001122' },
  negativeFillColor: { theme: 3, tint: -0.25 },
  negativeBorderColor: { indexed: 4 },
  axisColor: { argb: 'FF999999' },
};
test('extended bar colors remain live through assignment, import and export', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const palette = structuredClone(barColors);
  sheet.addConditionalFormatting({
    ref: 'A1:A4',
    rules: [{ ...bar, ...palette, negativeBarColorSameAsPositive: false }, bar],
  });
  const snapshot = sheet.model;
  palette.borderColor.argb = 'FF123456';
  palette.negativeFillColor.tint = 1;
  assert.deepEqual(snapshot.conditionalFormattings[0].rules[0].borderColor, barColors.borderColor);
  function verify(target) {
    const [first, second] = target.conditionalFormattings[0].rules;
    for (const [key, value] of Object.entries(palette)) {
      assert.deepEqual(first[key], value, key);
      assert.ok(!Object.isFrozen(first[key]));
    }
    assert.equal(first.negativeBarColorSameAsPositive, false);
    assert.equal(first.negativeBarBorderColorSameAsPositive, false);
    assert.equal(second.negativeFillColor, undefined);
    assert.deepEqual(first.color, bar.color);
  }
  verify(sheet);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  verify(copy.getWorksheet());
  copy.getWorksheet().conditionalFormattings[0].rules[0].axisColor.argb = 'FF888888';
  assert.equal(palette.axisColor.argb, barColors.axisColor.argb);
  palette.axisColor.argb = 'FF888888';
  const edited = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  verify(edited.getWorksheet());
  assert.deepEqual(edited.getWorksheet().conditionalFormattings[0].rules[1].borderColor, bar.color);
});

test('invalid data bar colors roll back on assignment and keep the bar on import', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  for (const key of Object.keys(barColors)) {
    assert.throws(() =>
      sheet.addConditionalFormatting({
        ref: 'A1:A4',
        rules: [bar, { ...bar, [key]: { theme: 12 } }],
      }),
    );
  }
  assert.equal(sheet.conditionalFormattings.length, 0);
  sheet.addConditionalFormatting({
    ref: 'A1:A4',
    rules: [{ ...bar, ...barColors, negativeBarColorSameAsPositive: false }],
  });
  const parts = unzipSync(await book.xlsx.writeBuffer()),
    path = 'xl/worksheets/sheet1.xml',
    xml = strFromU8(parts[path]);
  for (const replacement of [
    '<x14:axisColor/>',
    '<x14:axisColor rgb="bad"/>',
    '<x14:axisColor theme="4" indexed="3"/>',
    '<x14:axisColor theme="4"/><x14:axisColor theme="5"/>',
  ]) {
    const changed = xml.replace(/<x14:axisColor [^>]*\/>/, replacement);
    assert.notEqual(changed, xml);
    parts[path] = strToU8(changed);
    const [group] = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet()
      .conditionalFormattings;
    assert.equal(group.rules[0].type, 'dataBar', replacement);
    assert.deepEqual(group.rules[0].cfvo, bar.cfvo);
    assert.deepEqual(group.rules[0].negativeFillColor, barColors.negativeFillColor);
  }
});

const mappings = [
  { iconSet: '3Arrows', iconId: 2 },
  { iconSet: 'NoIcons' },
  { iconSet: '5Boxes', iconId: 4 },
];
test('custom icons retain family, explicit index and hidden positions without mutating input', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const icons = structuredClone(mappings);
  sheet.addConditionalFormatting({ ref: 'A1:A3', rules: [{ ...arrows, icons }] });
  const expected = [
    { iconSet: '3Arrows', iconId: 0 },
    { iconSet: 'NoIcons', iconId: 1 },
    mappings[2],
  ];
  assert.deepEqual(icons, mappings);
  icons[0].iconId = 0;
  function verify(target) {
    const [rule] = target.conditionalFormattings[0].rules;
    assert.equal(rule.custom, true);
    assert.deepEqual(rule.icons, expected);
    assert.ok(!Object.isFrozen(rule.icons) && !Object.isFrozen(rule.icons[0]));
    assert.equal(rule.reverse, true);
    assert.equal(rule.showValue, false);
  }
  assert.equal(sheet.conditionalFormattings[0].rules[0].icons, icons);
  const bytes = await book.xlsx.writeBuffer();
  assert.equal(icons[1].iconId, undefined);
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.ok(
    xml.includes(
      '<x14:cfIcon iconSet="3Arrows" iconId="0"/><x14:cfIcon iconSet="NoIcons" iconId="1"/><x14:cfIcon iconSet="5Boxes" iconId="4"/>',
    ),
  );
  verify((await new Workbook().xlsx.load(bytes)).getWorksheet());
});
test('an icon rule of the extension block holds its format itself', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const style = {
    font: { bold: true, color: { argb: 'FF112233' } },
    numFmt: '0.000',
    fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } },
  };
  const cfvo = [0, 33, 67].map((value) => ({ type: 'percent', value }));
  sheet.addConditionalFormatting({
    ref: 'A1:A3',
    rules: [
      { type: 'iconSet', iconSet: '3Stars', cfvo, style },
      { type: 'iconSet', iconSet: '3Arrows', cfvo, style: { font: { italic: true } } },
      { type: 'iconSet', iconSet: '3Triangles', cfvo },
    ],
  });
  const bytes = await book.xlsx.writeBuffer();
  const files = unzipSync(bytes);
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  const [stars, triangles] = xml.match(/<x14:cfRule .*?<\/x14:cfRule>/g);
  assert.doesNotMatch(xml, /<x14:cfRule [^>]*dxfId/);
  // The format follows the icons and takes the elements of the main namespace.
  assert.match(stars, /<\/x14:iconSet><x14:dxf><font>.*<\/font><numFmt .*<fill>.*<\/x14:dxf>/);
  assert.doesNotMatch(triangles, /x14:dxf/);
  assert.match(xml, /<cfRule type="iconSet" priority="2" dxfId="0">/);
  assert.match(strFromU8(files['xl/styles.xml']), /<dxfs count="1"><dxf><font><i\/>/);
  const loaded = await new Workbook().xlsx.load(bytes);
  const rules = loaded.getWorksheet().conditionalFormattings.flatMap(({ rules }) => rules);
  const styles = Object.fromEntries(rules.map((rule) => [rule.iconSet, rule.style]));
  assert.deepEqual(styles['3Stars'].font, style.font);
  assert.deepEqual(styles['3Stars'].fill, style.fill);
  assert.equal(styles['3Stars'].numFmt.formatCode, style.numFmt);
  assert.equal(styles['3Triangles'], undefined);
  assert.deepEqual(styles['3Arrows'].font, { italic: true });
});
test('invalid icon mappings roll back on assignment and are skipped on load', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  assert.throws(() =>
    sheet.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [{ ...arrows, custom: false, icons: mappings }],
    }),
  );
  for (const icons of [
    [],
    mappings.slice(1),
    [...mappings, ...mappings],
    ...[
      { iconSet: '3Other' },
      { iconSet: '3Stars', iconId: 3 },
      { iconSet: '5Boxes', iconId: -1 },
      { iconSet: '4Rating', iconId: 0.5 },
    ].map((first) => [first, ...mappings.slice(1)]),
  ]) {
    assert.throws(() =>
      sheet.addConditionalFormatting({ ref: 'A1:A3', rules: [{ ...arrows, custom: true, icons }] }),
    );
  }
  assert.equal(sheet.conditionalFormattings.length, 0);
  sheet.addConditionalFormatting({
    ref: 'A1:A3',
    rules: [{ ...arrows, custom: true, icons: mappings }],
  });
  const parts = unzipSync(await book.xlsx.writeBuffer()),
    path = 'xl/worksheets/sheet1.xml',
    xml = strFromU8(parts[path]);
  for (const replacement of [
    '',
    '<x14:cfIcon iconId="1"/>',
    '<x14:cfIcon iconSet="3Arrows" iconId=""/>',
    '<x14:cfIcon iconSet="3Arrows" iconId="5"/>',
  ]) {
    const changed = xml.replace(/<x14:cfIcon [^>]*\/>/, replacement);
    assert.notEqual(changed, xml);
    parts[path] = strToU8(changed);
    const loaded = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet();
    assert.deepEqual(loaded.conditionalFormattings, [], replacement);
    assert.equal(loaded.name, sheet.name);
  }
});

async function barPackage() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Bars');
  sheet.addConditionalFormatting({
    ref: 'A1:A10',
    rules: [
      {
        type: 'dataBar',
        color: { argb: 'FF00DD66' },
        cfvo: [
          { type: 'num', value: 0 },
          { type: 'num', value: 80 },
        ],
      },
    ],
  });
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const linked = strFromU8(parts[path]);
  const unlinked = linked.slice(0, linked.lastIndexOf('<extLst>')) + '</worksheet>';
  const empty = unlinked.replace(/<x14:id>[^<]+<\/x14:id>/, '<x14:id/>');
  assert.match(empty, /<x14:id\/>/);
  return { linked, unlinked, empty, bytes: (xml) => zipSync({ ...parts, [path]: strToU8(xml) }) };
}

test('an empty ExcelJS data bar marker falls back to the complete standard bar', async () => {
  const { empty, bytes } = await barPackage();
  const book = await new Workbook().xlsx.load(bytes(empty));
  const [group] = book.getWorksheet().conditionalFormattings;
  assert.equal(group.ref, 'A1:A10');
  assert.equal(group.rules[0].gradient, true);
  assert.deepEqual(group.rules[0].cfvo, [
    { type: 'num', value: 0 },
    { type: 'num', value: 80 },
  ]);
  assert.deepEqual(group.rules[0].color, { argb: 'FF00DD66' });
  const saved = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(saved)['xl/worksheets/sheet1.xml']);
  const id = xml.match(/<x14:id>([^<]+)<\/x14:id>/)?.[1];
  assert.ok(id && xml.includes(`<x14:cfRule type="dataBar" id="${id}">`));
  const copy = await new Workbook().xlsx.load(saved);
  assert.deepEqual(copy.getWorksheet().conditionalFormattings, [group]);
});

test('data bars without a usable extension keep the standard bar', async () => {
  const { empty, linked, unlinked, bytes } = await barPackage();
  const load = async (xml) => {
    assert.notEqual(xml, empty);
    return (await new Workbook().xlsx.load(bytes(xml))).getWorksheet().conditionalFormattings;
  };
  const marker = '<x14:id/>';
  for (const xml of [
    unlinked,
    linked.replace(/<x14:id>[^<]+<\/x14:id>/, marker),
    linked.replace('<xm:sqref>A1:A10', '<xm:sqref>B1:B10'),
    empty.replace(marker, ''),
    empty.replace('<extLst>', '<extLst/><extLst>'),
    empty.replace('{B025F937-', '{B125F937-'),
    empty.replace('</extLst>', '<ext/></extLst>'),
    empty.replace(marker, '<x14:id> </x14:id>'),
    empty.replace(marker, '<x14:id><x14:id/></x14:id>'),
    empty.replace(marker, '<x14:id value="bad"/>'),
    empty.replace(marker, marker + marker),
    empty.replace(marker, '<id/>'),
  ]) {
    const [group, ...others] = await load(xml);
    assert.deepEqual(others, []);
    assert.equal(group.ref, 'A1:A10');
    assert.deepEqual(group.rules[0].color, { argb: 'FF00DD66' });
    assert.deepEqual(group.rules[0].cfvo, [
      { type: 'num', value: 0 },
      { type: 'num', value: 80 },
    ]);
  }
  const [plain] = await load(empty.replace(/<color [^>]+\/>/, ''));
  assert.deepEqual(plain.rules[0].color, { argb: 'FF638EC6' });
  // A bar needs two valid thresholds.
  assert.deepEqual(await load(empty.replace(/<cfvo [^>]+\/>/, '')), []);
  assert.deepEqual(await load(empty.replace('val="80"', 'val=" "')), []);
  // Other text in a numeric threshold names a bound, such as a defined name.
  const [named] = await load(empty.replace('val="80"', 'val="Upper"'));
  assert.deepEqual(named.rules[0].cfvo[1], { type: 'num', value: 'Upper' });
});

test('late visual rule edits revalidate thresholds, icons and colors before capture', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rules = structuredClone([scale, { ...arrows, icons: mappings }, bar]);
  sheet.addConditionalFormatting({ ref: 'C1:C9', rules });
  for (const [entry, key, invalid] of [
    [rules[0].cfvo[1], 'value', 101],
    [rules[1].icons[0], 'iconId', 7],
    [rules[2].color, 'argb', 'not a color'],
  ]) {
    const before = entry[key];
    entry[key] = invalid;
    await assert.rejects(book.xlsx.writeBuffer(), RangeError);
    assert.throws(() => book.model, RangeError);
    entry[key] = before;
  }
  rules[0].cfvo[1].value = 75;
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(saved.getWorksheet().conditionalFormattings[0].rules[0].cfvo[1].value, 75);
});

test('the README traffic lights name stays live and saves as the standard icon family', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rule = { type: 'iconSet', iconSet: '3TrafficLights', cfvo: structuredClone(thresholds) };
  sheet.addConditionalFormatting({ ref: 'D2:D12', rules: [rule] });
  assert.equal(sheet.conditionalFormattings[0].rules[0], rule);
  rule.reverse = true;
  rule.cfvo[1].value = 40;
  const bytes = await book.xlsx.writeBuffer();
  assert.equal(rule.iconSet, '3TrafficLights');
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<iconSet iconSet="3TrafficLights1"/);
  const copy = await new Workbook().xlsx.load(bytes);
  const saved = copy.getWorksheet().conditionalFormattings[0].rules[0];
  assert.equal(saved.iconSet, '3TrafficLights1');
  assert.equal(saved.reverse, true);
  assert.deepEqual(saved.cfvo, rule.cfvo);
  const again = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.deepEqual(again.getWorksheet().conditionalFormattings[0].rules[0], saved);
});

test('default traffic lights use three thresholds and reject lookalikes and custom icon aliases', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rule = { type: 'iconSet', iconSet: '3TrafficLights' };
  for (const invalid of [
    { ...rule, iconSet: '3TrafficLights0' },
    { ...rule, iconSet: null },
    { ...rule, cfvo: thresholds.slice(0, 2) },
    {
      ...rule,
      icons: [{ iconSet: '3TrafficLights' }, { iconSet: 'NoIcons' }, { iconSet: '3Arrows' }],
    },
  ])
    assert.throws(
      () => sheet.addConditionalFormatting({ ref: 'A1', rules: [invalid] }),
      RangeError,
    );
  assert.equal(sheet.conditionalFormattings.length, 0);
  sheet.addConditionalFormatting({ ref: 'A1', rules: [rule, { type: 'iconSet' }] });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const [explicit, omitted] = copy.getWorksheet().conditionalFormattings[0].rules;
  assert.equal(explicit.iconSet, '3TrafficLights1');
  assert.equal(explicit.cfvo.length, 3);
  assert.deepEqual(explicit.cfvo, omitted.cfvo);
});

test('percent thresholds keep a cell reference through XLSX', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.addConditionalFormatting({
    ref: 'A1:A5',
    rules: [
      {
        type: 'iconSet',
        iconSet: '3Arrows',
        cfvo: [
          { type: 'percent', value: 0 },
          { type: 'percent', value: 33 },
          { type: 'percent', value: '$A$12' },
        ],
      },
    ],
  });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const [rule] = copy.getWorksheet().conditionalFormattings[0].rules;
  assert.deepEqual(rule.cfvo[2], { type: 'percent', value: '$A$12' });
});

test('named thresholds keep their text in scales, bars and icon sets through XLSX', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const stops = [
    { type: 'num', value: 'Lower' },
    { type: 'percent', value: 'Mid_point' },
  ];
  const rules = [
    { type: 'colorScale', cfvo: stops, color: colors.slice(0, 2) },
    {
      type: 'dataBar',
      cfvo: [
        { type: 'num', value: 'Lower' },
        { type: 'percentile', value: 'Upper' },
      ],
    },
    { type: 'iconSet', iconSet: '3Arrows', cfvo: [...stops, { type: 'num', value: 5 }] },
    { type: 'iconSet', iconSet: '3Stars', cfvo: [...stops, { type: 'num', value: 'Upper' }] },
  ];
  sheet.addConditionalFormatting({ ref: 'A1:A5', rules });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet().conditionalFormattings[0].rules;
  assert.deepEqual(
    loaded.map((rule) => rule.cfvo),
    rules.map((rule) => rule.cfvo),
  );
});

test('loose visual rule flags read null as unset and 0 or 1 as flags', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  const cfvo = [{ type: 'min' }, { type: 'max' }];
  const flags = [
    'gradient',
    'border',
    'showValue',
    'negativeBarColorSameAsPositive',
    'negativeBarBorderColorSameAsPositive',
  ];
  for (const [i, value] of [null, 0, 1].entries())
    sheet.addConditionalFormatting({
      ref: `A${i + 1}`,
      rules: [
        { type: 'dataBar', cfvo, ...Object.fromEntries(flags.map((key) => [key, value])) },
        {
          type: 'iconSet',
          iconSet: '3Arrows',
          reverse: value,
          showValue: value,
          custom: value === 1 ? 0 : value,
        },
      ],
    });
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const read = loaded.worksheets[0].conditionalFormattings.map(({ rules }) => [
    flags.map((key) => rules[0][key]),
    [rules[1].reverse, rules[1].showValue],
  ]);
  assert.deepEqual(read, [
    [
      [true, false, true, true, true],
      [false, true],
    ],
    [
      [false, false, false, false, false],
      [false, false],
    ],
    [
      [true, true, true, true, true],
      [true, true],
    ],
  ]);
  assert.throws(
    () =>
      sheet.addConditionalFormatting({
        ref: 'B1',
        rules: [{ type: 'dataBar', cfvo, gradient: 'no' }],
      }),
    TypeError,
  );
});

test('bar lengths that a file does not give are those of the file format', async () => {
  const book = new Workbook();
  book.addWorksheet().addConditionalFormatting({ ref: 'A1:A3', rules: [{ type: 'dataBar' }] });
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(
    strFromU8(files[path])
      .replaceAll(/ (minLength|maxLength)="\d+"/g, '')
      .replaceAll(/<extLst>.*?<\/extLst>/g, ''),
  );
  const loaded = await new Workbook().xlsx.load(zipSync(files));
  const [rule] = loaded.getWorksheet().conditionalFormattings[0].rules;
  assert.deepEqual([rule.minLength, rule.maxLength], [10, 90]);
});
