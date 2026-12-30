import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const style = {
  font: { bold: true, color: { argb: 'FF112233' } },
  fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFEEEEFF' } },
  border: { top: { style: 'thin' } },
  numFmt: '0.00%',
};
test('crossed conditional ranges generate text formulas from the first normalized corner', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Search');
  const group = { ref: '$D$6:$B$3 H7:F9', rules: [{ type: 'containsText', text: 'ok' }] };
  sheet.addConditionalFormatting(group);
  const bytes = await book.xlsx.writeBuffer();
  assert.equal(sheet.conditionalFormattings[0], group);
  assert.equal(group.ref, '$D$6:$B$3 H7:F9');
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.match(xml, /sqref="B3:D6 F7:H9"/);
  assert.ok(xml.includes('SEARCH("ok",B3)'));
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet().conditionalFormattings[0].ref, 'B3:D6 F7:H9');
  for (const ref of ['B2:A1 D6:B0', 'D6:Other!B3', 'XFE4:C3']) {
    assert.throws(() => sheet.addConditionalFormatting({ ...group, ref }), RangeError);
    assert.equal(sheet.conditionalFormattings.length, 1);
  }
});

test('boolean conditional operands survive live edits, detached models and two saves', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Flags');
  const rule = { type: 'expression', formulae: [false] };
  sheet.addConditionalFormatting({
    ref: 'A1:A2',
    rules: [
      rule,
      { type: 'cellIs', operator: 'equal', formulae: [true] },
      { type: 'cellIs', operator: 'between', formulae: [false, true] },
    ],
  });
  const values = (s) => s.conditionalFormattings[0].rules.map((r) => r.formulae);
  assert.deepEqual(values(sheet), [[false], [true], [false, true]]);
  const copy = new Workbook();
  copy.model = book.model;
  rule.formulae[0] = true;
  assert.deepEqual(values(sheet)[0], [true]);
  assert.deepEqual(values(copy.getWorksheet())[0], [false]);
  const bytes = await copy.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<formula>false<\/formula><formula>true<\/formula>/);
  const first = await new Workbook().xlsx.load(bytes);
  const second = await new Workbook().xlsx.load(await first.xlsx.writeBuffer());
  for (const loaded of [first, second])
    assert.deepEqual(values(loaded.getWorksheet()), [['false'], ['true'], ['false', 'true']]);
});

test('boolean conditional formulas do not coerce other inputs or mask missing bounds', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Flags');
  for (const formulae of [
    [null],
    [{}],
    [undefined],
    [NaN],
    [Infinity],
    [new Boolean(false)],
    [''],
    [],
  ]) {
    assert.throws(
      () =>
        sheet.addConditionalFormatting({ ref: 'A1', rules: [{ type: 'expression', formulae }] }),
      RangeError,
    );
  }
  assert.throws(
    () =>
      sheet.addConditionalFormatting({
        ref: 'A1',
        rules: [{ type: 'cellIs', operator: 'between', formulae: [false] }],
      }),
    RangeError,
  );
  assert.equal(sheet.conditionalFormattings.length, 0);
  const rule = { type: 'cellIs', operator: 'equal', formulae: [false] };
  sheet.addConditionalFormatting({ ref: 'A1', rules: [rule] });
  rule.formulae[0] = {};
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  assert.equal(rule.priority, undefined);
  rule.formulae[0] = false;
  await book.xlsx.writeBuffer();
  assert.equal(rule.priority, 1);
});

test('ExcelJS model differential styles omit null fields and decode number format records', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const model = sheet.model;
  const style = {
    alignment: null,
    fill: null,
    border: null,
    font: { bold: true },
    numFmt: null,
    protection: null,
  };
  const rule = { type: 'expression', formulae: ['A1>0'], style, priority: 1 };
  model.conditionalFormattings = [
    {
      ref: 'A1',
      rules: [
        rule,
        { ...rule, priority: 2, style: { ...style, numFmt: { id: 2, formatCode: '0.00' } } },
      ],
    },
  ];
  sheet.model = model;
  const rules = sheet.conditionalFormattings[0].rules;
  assert.deepEqual(rules[0].style, { font: { bold: true } });
  assert.equal(rules[1].style.numFmt, '0.00');
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(saved.getWorksheet().conditionalFormattings[0].rules[1].style.numFmt, {
    id: 2,
    formatCode: '0.00',
  });
  rule.style.numFmt = { id: 2, formatCode: 17 };
  assert.throws(() => {
    sheet.model = model;
  });
  assert.equal(sheet.conditionalFormattings[0].rules, rules);
});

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
  assert.deepEqual(first.rules[0].style.numFmt, { id: 10, formatCode: '0.00%' });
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
test('removal filters see the original live groups and keep truthy results', () => {
  const sheet = new Workbook().addWorksheet();
  const original = sheet.conditionalFormattings;
  const group = (ref) => ({ ref, rules: [{ type: 'expression', formulae: ['TRUE'] }] });
  const [a, b, c] = ['A1', 'B2', 'C3'].map(group);
  for (const item of [a, b, c]) sheet.addConditionalFormatting(item);
  const seen = [];
  sheet.removeConditionalFormatting((item, index, groups) => {
    assert.equal(groups, original);
    assert.equal(item, groups[index]);
    seen.push(item.ref);
    if (index === 0) sheet.addConditionalFormatting(group('D4'));
    return index === 1 ? 0 : item.ref;
  });
  assert.deepEqual(seen, ['A1', 'B2', 'C3']);
  assert.equal(original.length, 4);
  const kept = sheet.conditionalFormattings;
  assert.notEqual(kept, original);
  assert.equal(kept.length, 2);
  assert.equal(kept[0], a);
  assert.equal(kept[1], c);
  const failure = new Error('predicate');
  assert.throws(
    () =>
      sheet.removeConditionalFormatting((item) => {
        if (item === c) throw failure;
        return false;
      }),
    (e) => e === failure,
  );
  assert.equal(sheet.conditionalFormattings, kept);
  assert.deepEqual(kept, [a, c]);
  sheet.removeConditionalFormatting(-1);
  assert.equal(sheet.conditionalFormattings, kept);
  assert.deepEqual(kept, [a]);
  sheet.removeConditionalFormatting(null);
  assert.deepEqual(sheet.conditionalFormattings, []);
  assert.deepEqual(kept, [a]);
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
test('invalid assignments and rule limits leave the workbook intact and dangling styles are ignored', async () => {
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
  assert.equal(w.getWorksheet(), s);
  const [group] = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet()
    .conditionalFormattings;
  assert.deepEqual(
    group.rules.map((rule) => [rule.type, rule.style]),
    [
      ['expression', undefined],
      ['aboveAverage', undefined],
    ],
  );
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
    assert.equal(sheet.conditionalFormattings[0].rules[1].priority, expected[0]);
    assert.equal(sheet.conditionalFormattings[1].rules[0].priority, expected[1]);
  }
});

test('a zero priority asks for the next free one', async () => {
  const rule = (priority) => ({ type: 'expression', formulae: ['TRUE'], priority });
  const priorities = (groups) => groups.flatMap(({ rules }) => rules.map((r) => r.priority));
  for (const streaming of [false, true]) {
    const book = streaming ? new stream.xlsx.WorkbookWriter({ useStyles: true }) : new Workbook();
    const single = book.addWorksheet('Single');
    single.addConditionalFormatting({ ref: 'A1', rules: [rule(0)] });
    const several = book.addWorksheet('Several');
    several.addConditionalFormatting({ ref: 'A1', rules: [rule(0), rule(4), rule()] });
    several.addConditionalFormatting({ ref: 'B1', rules: [rule('0'), rule(NaN)] });
    let bytes;
    if (streaming) {
      await book.commit();
      bytes = book.stream.read();
    } else {
      const copy = new Workbook();
      copy.model = book.model;
      bytes = await copy.xlsx.writeBuffer();
      assert.deepEqual(await book.xlsx.writeBuffer(), bytes);
      // ExcelJS also publishes the number on the rule.
      assert.equal(single.conditionalFormattings[0].rules[0].priority, 1);
    }
    const loaded = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(priorities(loaded.getWorksheet('Single').conditionalFormattings), [1]);
    assert.deepEqual(
      priorities(loaded.getWorksheet('Several').conditionalFormattings),
      [5, 4, 6, 7, 8],
    );
  }
  const sheet = new Workbook().addWorksheet();
  for (const invalid of [-1, 1.5, '-1', 'first', Infinity, 2147483648])
    assert.throws(() => sheet.addConditionalFormatting({ ref: 'A1', rules: [rule(invalid)] }), {
      message: 'Invalid conditional priority',
    });
});

test('rules without a usable priority in a file are kept in order', async () => {
  const book = new Workbook();
  const cfvo = ['0', '33', '67'].map((value) => ({ type: 'percent', value }));
  book.addWorksheet().addConditionalFormatting({
    ref: 'A1:A3',
    rules: [
      { type: 'expression', formulae: ['A1>1'] },
      { type: 'expression', formulae: ['A1>2'] },
      { type: 'iconSet', iconSet: '3Stars', cfvo },
    ],
  });
  const path = 'xl/worksheets/sheet1.xml';
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[path]);
  assert.ok(xml.includes('priority="1"') && xml.includes('priority="2"'));
  files[path] = strToU8(xml.replace('priority="1"', 'priority="0"').replace('priority="2"', ''));
  const copy = await new Workbook().xlsx.load(zipSync(files));
  const { rules } = copy.getWorksheet().conditionalFormattings[0];
  assert.deepEqual(
    rules.map((rule) => rule.formulae?.[0] ?? rule.type),
    ['A1>1', 'A1>2', 'iconSet'],
  );
  const saved = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.deepEqual(
    saved
      .getWorksheet()
      .conditionalFormattings[0].rules.map((rule) => [
        rule.formulae?.[0] ?? rule.type,
        rule.priority,
      ]),
    [
      ['iconSet', 3],
      ['A1>1', 4],
      ['A1>2', 5],
    ],
  );
});

test('conditional edits remain live and validated snapshots stay independent', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rule = { type: 'expression', formulae: ['A1>1'], style: { font: { bold: true } } };
  const group = { ref: 'A1', rules: [rule] };
  const list = sheet.conditionalFormattings;
  sheet.addConditionalFormatting(group);
  assert.equal(sheet.conditionalFormattings, list);
  assert.equal(list[0], group);
  const model = sheet.model;
  assert.equal(rule.priority, undefined);
  group.ref = 'A1:A3';
  rule.formulae[0] = 'A1>2';
  rule.style.font.italic = true;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(rule.priority, 1);
  const loaded = copy.getWorksheet().conditionalFormattings[0];
  assert.equal(loaded.ref, group.ref);
  assert.deepEqual(loaded.rules[0].formulae, rule.formulae);
  assert.deepEqual(loaded.rules[0].style.font, rule.style.font);
  assert.equal(loaded.rules[0].priority, rule.priority);
  loaded.rules[0].style.font.bold = false;
  loaded.rules[0].formulae[0] = 'A1>3';
  const again = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  const final = again.getWorksheet().conditionalFormattings[0].rules[0];
  assert.deepEqual(final.formulae, ['A1>3']);
  // Unlike ExcelJS, a rule format keeps a flag that is switched off.
  assert.equal(final.style.font.bold, false);
  assert.equal(final.style.font.italic, true);
  assert.equal(model.conditionalFormattings[0].ref, 'A1');
  assert.equal(model.conditionalFormattings[0].rules[0].priority, undefined);
  sheet.model = model;
  model.conditionalFormattings[0].rules[0].formulae[0] = 'FALSE';
  assert.deepEqual(sheet.conditionalFormattings[0].rules[0].formulae, ['A1>1']);
});

test('invalid live rules block model capture and export before publishing any priorities', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const first = { type: 'expression', formulae: ['TRUE'] };
  const groups = [{ ref: 'A1', rules: [first] }];
  sheet.conditionalFormattings = groups;
  assert.equal(sheet.conditionalFormattings, groups);
  assert.throws(() => {
    sheet.conditionalFormattings = [{ ref: 'A1', rules: [] }];
  });
  assert.equal(sheet.conditionalFormattings, groups);
  for (const invalid of [
    { ref: 'bad', rules: [first] },
    { ref: 'B1', rules: [] },
    { ref: 'B1', rules: [{ type: 'expression', formulae: [] }] },
    { ref: 'B1', rules: [{ ...first, style: { font: { size: -1 } } }] },
    { ref: 'B1', rules: [{ ...first, priority: -1 }] },
  ]) {
    groups.push(invalid);
    assert.throws(() => sheet.model);
    await assert.rejects(book.xlsx.writeBuffer());
    assert.equal(first.priority, undefined);
    groups.pop();
  }
  const other = { type: 'expression', formulae: ['FALSE'] };
  groups.push({ ref: 'C1', rules: [first, other] });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    copy.getWorksheet().conditionalFormattings.flatMap((g) => g.rules.map((r) => r.priority)),
    [1, 1, 2],
  );
  assert.equal(other.priority, 2);
});

test('frozen conditional inputs serialize without requiring writes to the caller', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rule = Object.freeze({ type: 'expression', formulae: Object.freeze(['TRUE']) });
  sheet.addConditionalFormatting(Object.freeze({ ref: 'C1', rules: Object.freeze([rule]) }));
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().conditionalFormattings[0].rules[0].priority, 1);
  assert.equal(rule.priority, undefined);
});

test('a repeated rule uses one slot at the priority ceiling and reads its formula once', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  let reads = 0;
  const shared = {
    type: 'expression',
    get formulae() {
      return ++reads === 1 ? ['TRUE'] : [];
    },
  };
  sheet.conditionalFormattings.push(
    {
      ref: 'B1',
      rules: [shared, { type: 'expression', formulae: ['TRUE'], priority: 2147483646 }],
    },
    { ref: 'B2', rules: [shared] },
  );
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(reads, 1);
  assert.equal(shared.priority, 2147483647);
  for (const group of copy.getWorksheet().conditionalFormattings)
    assert.equal(group.rules[0].priority, 2147483647);
});

test('each loaded differential format has one editable style per workbook', async () => {
  const book = new Workbook();
  for (const name of ['One', 'Two']) {
    const sheet = book.addWorksheet(name);
    for (const ref of ['A1', 'B1', 'C1'])
      sheet.addConditionalFormatting({
        ref,
        rules: [
          {
            type: 'expression',
            formulae: ['TRUE'],
            style: { font: { bold: true, ...(ref === 'C1' && { name: 'Arial' }) } },
          },
        ],
      });
  }
  const bytes = await book.xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes);
  const styles = (book) =>
    book.worksheets.flatMap((s) => s.conditionalFormattings.map((g) => g.rules[0].style));
  const transferred = new Workbook();
  transferred.model = copy.model;
  const [left, , different, right] = styles(transferred);
  assert.equal(left, right);
  assert.notEqual(left, different);
  assert.notEqual(left, styles(copy)[0]);
  const [a, b, c, d] = styles(copy);
  assert.equal(a, b);
  assert.equal(a, d);
  assert.notEqual(a, c);
  a.font.italic = true;
  assert.equal(b.font.italic, true);
  assert.equal(d.font.italic, true);
  assert.equal(c.font.italic, undefined);
  const fresh = await new Workbook().xlsx.load(bytes);
  assert.equal(styles(fresh)[0].font.italic, undefined);
  const second = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.deepEqual(
    styles(second).map((s) => s.font.italic),
    [true, true, undefined, true, true, undefined],
  );
});

test('generated search formulas apply the formula limit after doubling quotes', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const text = '"'.repeat(4080) + 'abcde';
  const rule = { type: 'containsText', text };
  const ref = '$A$1:A3 XFD1048576';
  assert.throws(
    () => sheet.addConditionalFormatting({ ref, rules: [{ ...rule, text: text + 'x' }] }),
    /conditional formula/,
  );
  assert.equal(sheet.conditionalFormattings.length, 0);
  sheet.addConditionalFormatting({ ref, rules: [rule] });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const [saved] = copy.getWorksheet().conditionalFormattings[0].rules;
  assert.equal(saved.text, text);
  assert.equal(saved.formulae[0].length, 8192);
  assert.ok(saved.formulae[0].endsWith('abcde",A1)))'));
});

test('each occurrence of a shared search rule is checked against its own anchor', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rule = { type: 'containsText', text: '"'.repeat(4080) };
  sheet.addConditionalFormatting({ ref: 'A1', rules: [rule] });
  const second = { ref: 'B2', rules: [rule] };
  sheet.addConditionalFormatting(second);
  second.ref = 'XFD1048576';
  assert.throws(() => sheet.model, /conditional formula/);
  await assert.rejects(book.xlsx.writeBuffer(), /conditional formula/);
  assert.equal(rule.priority, undefined);
  rule.formulae = ['TRUE'];
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const group of copy.getWorksheet().conditionalFormattings) {
    assert.deepEqual(group.rules[0].formulae, ['TRUE']);
    assert.equal(group.rules[0].priority, 1);
  }
});

test('loaded criteria keep their formulae until cleared for regeneration', async () => {
  const book = new Workbook();
  book.addWorksheet().addConditionalFormatting({
    ref: 'B2:B8',
    rules: [
      { type: 'containsText', text: 'Open' },
      { type: 'timePeriod', timePeriod: 'today' },
    ],
  });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const group = copy.getWorksheet().conditionalFormattings[0];
  group.ref = 'C3:C9';
  group.rules[0].text = 'Paid';
  group.rules[1].timePeriod = 'tomorrow';
  async function formulas() {
    const saved = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    return saved.getWorksheet().conditionalFormattings[0].rules.map((rule) => rule.formulae[0]);
  }
  assert.deepEqual(await formulas(), ['NOT(ISERROR(SEARCH("Open",B2)))', 'FLOOR(B2,1)=TODAY()']);
  for (const rule of group.rules) delete rule.formulae;
  assert.deepEqual(await formulas(), ['NOT(ISERROR(SEARCH("Paid",C3)))', 'FLOOR(C3,1)=TODAY()+1']);
});

test('workbook model copies keep shared conditional rules and their nested edits across tabs', () => {
  const book = new Workbook();
  const one = book.addWorksheet('One');
  const two = book.addWorksheet('Two');
  const rule = { type: 'expression', formulae: ['A1>0'], style: { font: { bold: true } } };
  one.addConditionalFormatting({ ref: 'A1', rules: [rule] });
  two.addConditionalFormatting({ ref: 'C1', rules: [rule] });
  two.addConditionalFormatting({ ref: 'D1', rules: [{ ...rule }] });
  two.addConditionalFormatting({ ref: 'E1', rules: [structuredClone(rule)] });
  const model = book.model;
  const captured = model.worksheets[0].conditionalFormattings[0].rules[0];
  assert.equal(captured, model.worksheets[1].conditionalFormattings[0].rules[0]);
  assert.notEqual(captured, rule);
  assert.notEqual(captured, one.model.conditionalFormattings[0].rules[0]);
  assert.notEqual(
    one.model.conditionalFormattings[0].rules[0],
    two.model.conditionalFormattings[0].rules[0],
  );
  const copy = new Workbook();
  copy.model = model;
  const edited = copy.worksheets[0].conditionalFormattings[0].rules[0];
  const [same, shallow, other] = copy.worksheets[1].conditionalFormattings.map((g) => g.rules[0]);
  assert.equal(edited, same);
  assert.notEqual(edited, shallow);
  edited.formulae[0] = 'A1>10';
  edited.style.font.italic = true;
  assert.equal(shallow.formulae[0], 'A1>10');
  assert.equal(shallow.style.font.italic, true);
  assert.equal(other.formulae[0], 'A1>0');
  assert.equal(other.style.font.italic, undefined);
  assert.deepEqual(rule, captured);
  assert.equal(captured.formulae[0], 'A1>0');
  assert.equal(captured.priority, undefined);
});

test('shared conditional lists, groups and thresholds survive a workbook model transfer', async () => {
  const book = new Workbook();
  const cfvo = [0, 33, 67].map((value) => ({ type: 'percent', value }));
  const icons = { type: 'iconSet', iconSet: '3Arrows', cfvo };
  const group = { ref: 'B2:B6', rules: [icons] };
  const groups = [group];
  book.addWorksheet('One').conditionalFormattings = groups;
  book.addWorksheet('Two').conditionalFormattings = groups;
  const three = book.addWorksheet('Three');
  three.addConditionalFormatting(group);
  three.addConditionalFormatting({
    ref: 'C2:C6',
    rules: [{ type: 'colorScale', cfvo, color: [{ theme: 1 }, { theme: 2 }, { theme: 3 }] }],
  });
  const model = book.model;
  assert.equal(
    model.worksheets[0].conditionalFormattings,
    model.worksheets[1].conditionalFormattings,
  );
  const copy = new Workbook();
  copy.model = structuredClone(model);
  const [a, b, c] = copy.worksheets.map((s) => s.conditionalFormattings);
  assert.equal(a, b);
  assert.notEqual(b, c);
  assert.equal(a[0], c[0]);
  a[0].rules[0].cfvo[1].value = 45;
  assert.equal(c[1].rules[0].cfvo[1].value, 45);
  assert.equal(cfvo[1].value, 33);
  assert.equal(model.worksheets[0].conditionalFormattings[0].rules[0].cfvo[1].value, 33);
  const loaded = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  for (const sheet of loaded.worksheets)
    for (const entry of sheet.conditionalFormattings)
      assert.equal(entry.rules[0].cfvo[1].value, 45);
});

test('one workbook capture reads shared conditional options once without assigning priorities', () => {
  const book = new Workbook();
  let reads = 0;
  const rule = {
    type: 'expression',
    get formulae() {
      reads++;
      return ['TRUE'];
    },
  };
  for (const name of ['One', 'Two'])
    book.addWorksheet(name).conditionalFormattings.push({ ref: 'A1', rules: [rule] });
  const model = book.model;
  assert.equal(reads, 1);
  assert.equal(rule.priority, undefined);
  assert.equal(model.worksheets[1].conditionalFormattings[0].rules[0].priority, undefined);
  const second = book.model;
  assert.equal(reads, 2);
  assert.notEqual(
    second.worksheets[0].conditionalFormattings[0].rules[0],
    model.worksheets[0].conditionalFormattings[0].rules[0],
  );
});

test('every conditional group is validated before publishing a workbook with shared rules', () => {
  const book = new Workbook();
  const first = book.addWorksheet('One');
  const second = book.addWorksheet('Two');
  const rule = { type: 'expression', formulae: ['TRUE'] };
  for (const sheet of book.worksheets) sheet.addConditionalFormatting({ ref: 'A1', rules: [rule] });
  const model = book.model;
  model.worksheets[1].conditionalFormattings[0].ref = 'XFE1';
  assert.throws(() => {
    book.model = model;
  }, RangeError);
  assert.equal(book.worksheets[0], first);
  assert.equal(book.worksheets[1], second);
  second.conditionalFormattings[0].ref = 'XFE1';
  assert.throws(() => book.model, RangeError);
  assert.equal(rule.priority, undefined);
});

test('cell and conditional styles link at the original depth in either sheet order', () => {
  for (const order of [['Rules', 'Styles'], ['Styles', 'Rules'], ['Styles']]) {
    const book = new Workbook();
    for (const name of order) book.addWorksheet(name);
    const cells = book.getWorksheet('Styles');
    const rules = book.getWorksheet('Rules') ?? cells;
    const font = { bold: true, color: { argb: 'FF102030' } };
    const shared = { font };
    cells.getCell('A1').value = 1;
    cells.getCell('A1').style = shared;
    cells.getColumn(2).width = 16;
    cells.getColumn(2).style = shared;
    cells.getRow(1).style = shared;
    const styles = [shared, { font }, { font: { color: font.color } }, structuredClone(shared)];
    styles.forEach((style, i) =>
      rules.addConditionalFormatting({
        ref: 'C' + (i + 1),
        rules: [{ type: 'expression', formulae: ['TRUE'], style }],
      }),
    );
    const copy = new Workbook();
    if (order.length === 1) copy.addWorksheet('Styles').model = cells.model;
    else copy.model = book.model;
    const grid = copy.getWorksheet('Styles');
    const [whole, part, color, other] = (
      copy.getWorksheet('Rules') ?? grid
    ).conditionalFormattings.map((g) => g.rules[0].style);
    const cell = grid.getCell('A1');
    assert.equal(whole, cell.style);
    assert.equal(whole, grid.getColumn(2).style);
    assert.notEqual(whole, grid.getRow(1).style);
    assert.notEqual(whole, part);
    assert.equal(whole.font, part.font);
    assert.notEqual(whole.font, color.font);
    assert.equal(whole.font.color, color.font.color);
    assert.notEqual(whole.font.color, other.font.color);
    cell.font.italic = true;
    color.font.color.argb = 'FF778899';
    assert.equal(part.font.italic, true);
    assert.equal(cell.font.color.argb, 'FF778899');
    assert.equal(other.font.color.argb, 'FF102030');
    assert.equal(grid.getRow(1).font.italic, undefined);
    assert.deepEqual(shared, other);
    whole.font = { name: 'Arial' };
    assert.equal(cell.font.name, 'Arial');
    assert.equal(part.font.italic, true);
  }
});

test('model capture reads shared conditional style getters once and keeps priorities private', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Rules');
  let reads = 0;
  const shared = {
    get font() {
      reads++;
      return { bold: true };
    },
  };
  sheet.getCell('A1').value = 1;
  sheet.getCell('A1').style = shared;
  const rule = { type: 'expression', formulae: ['TRUE'], style: shared };
  sheet.addConditionalFormatting({ ref: 'A1', rules: [rule] });
  reads = 0;
  const model = sheet.model;
  assert.equal(reads, 1);
  assert.equal(model.rows[0].cells[0].style, model.conditionalFormattings[0].rules[0].style);
  assert.equal(rule.priority, undefined);
  model.rows[0].cells[0].style.font.size = -1;
  assert.throws(() => {
    sheet.model = model;
  }, RangeError);
  assert.equal(sheet.getCell('A1').style, shared);
});

test('rule links to an exposed cell style survive repeated worksheet model transfers', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Rules');
  const original = sheet.getCell('A1');
  original.value = 1;
  original.font = { bold: true };
  const rule = { type: 'expression', formulae: ['TRUE'], style: original.style };
  sheet.addConditionalFormatting({ ref: 'B1', rules: [rule] });
  for (let i = 0; i < 2; i++) {
    const model = sheet.model;
    sheet.model = model;
    const restored = sheet.conditionalFormattings[0].rules[0];
    assert.equal(restored.style, sheet.getCell('A1').style);
    restored.style.font.italic = true;
    assert.notEqual(restored.style, model.conditionalFormattings[0].rules[0].style);
    assert.equal(original.font.italic, undefined);
  }
});

test('shared colors link cells, conditional styles, scales and bar colors through model copies', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  let reads = 0;
  const color = {
    get argb() {
      reads++;
      return 'FF102030';
    },
  };
  const scale = [color, { theme: 3 }];
  sheet.getCell('A1').value = 3;
  sheet.getCell('A1').font = { color };
  sheet.addConditionalFormatting({
    ref: 'B2',
    rules: [
      { type: 'expression', formulae: ['TRUE'], style: { font: { color } } },
      { type: 'colorScale', color: scale, cfvo: [{ type: 'min' }, { type: 'max' }] },
      { type: 'colorScale', color: scale, cfvo: [{ type: 'min' }, { type: 'max' }] },
      { type: 'dataBar', color, borderColor: color },
    ],
  });
  reads = 0;
  const model = book.model;
  assert.equal(reads, 1);
  const copy = new Workbook();
  copy.model = model;
  const [rule, a, b, bar] = copy.getWorksheet().conditionalFormattings[0].rules;
  assert.equal(a.color, b.color);
  assert.equal(rule.style.font.color, a.color[0]);
  assert.equal(bar.color, bar.borderColor);
  bar.color.argb = 'FF778899';
  assert.equal(a.color[0].argb, 'FF778899');
  assert.equal(copy.getWorksheet().getCell('A1').font.color.argb, 'FF778899');
  assert.equal(color.argb, 'FF102030');
});

test('repeated conditional groups read their rules accessor once per workbook snapshot', () => {
  const book = new Workbook();
  const rules = [{ type: 'expression', formulae: ['TRUE'] }];
  let reads = 0;
  const group = {
    ref: 'A1',
    get rules() {
      reads++;
      return rules;
    },
  };
  for (const name of ['One', 'Two']) book.addWorksheet(name).conditionalFormattings.push(group);
  const model = book.model;
  assert.equal(reads, 1);
  assert.equal(
    model.worksheets[0].conditionalFormattings[0],
    model.worksheets[1].conditionalFormattings[0],
  );
});

function writtenModel(style) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').value = 2;
  sheet.addTable({ name: 'Items', ref: 'B2', columns: [{ name: 'Qty' }], rows: [[1], [2]] });
  const model = book.model;
  const input = model.worksheets[0];
  input.tables[0].columns[0].style = style;
  input.conditionalFormattings = [
    { ref: 'A1', rules: [{ type: 'expression', formulae: ['A1>0'], priority: 1, style }] },
  ];
  return model;
}

test('written ExcelJS models use the current differential code and keep linked styles', async () => {
  for (const [numFmtId, numFmt] of [
    [0, 'General'],
    [2, '0.00'],
    [164, '[Red]0.000;[Blue]-0.000'],
    [2, '0.0%'],
  ]) {
    const style = { numFmtId, numFmt, font: { bold: true } };
    const model = writtenModel(style);
    const input = model.worksheets[0];
    input.rows[0].cells[0].style = style;
    const book = new Workbook();
    const single = new Workbook().addWorksheet('Data');
    book.model = model;
    single.model = input;
    for (const sheet of [book.getWorksheet(), single]) {
      const column = sheet.getTable('Items').getColumn(0);
      const rule = sheet.conditionalFormattings[0].rules[0];
      assert.equal(rule.style, column.style);
      assert.equal(sheet.getCell('A1').style, rule.style);
      assert.equal(rule.style.numFmt, numFmt);
      assert.equal(Object.hasOwn(rule.style, 'numFmtId'), false);
      rule.style.numFmt = '0.000%';
      assert.equal(column.style.numFmt, '0.000%');
      assert.equal(sheet.getCell('A1').numFmt, '0.000%');
      column.style.font.italic = true;
      assert.equal(rule.style.font.italic, true);
      assert.deepEqual(style, { numFmtId, numFmt, font: { bold: true } });
    }
    const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    const [group] = loaded.getWorksheet().conditionalFormattings;
    assert.equal(group.rules[0].style.numFmt.formatCode, '0.000%');
    assert.equal(loaded.getWorksheet().getTable('Items').getColumn(0).style.numFmt, '0.000%');
  }
});

test('invalid differential IDs and ordinary cell format IDs cannot replace a live model', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  const held = sheet.getCell('A1');
  held.value = 'held';
  for (const style of [
    ...[-1, 1.5, 2 ** 32, NaN, Infinity, '2', null].map((numFmtId) => ({
      numFmt: '0.00',
      numFmtId,
    })),
    { numFmtId: 2 },
    { numFmtId: 164, numFmt: undefined },
    { numFmtId: 2, numFmt: '' },
  ]) {
    const model = writtenModel(style);
    assert.throws(() => {
      book.model = model;
    }, RangeError);
    assert.throws(() => {
      sheet.model = model.worksheets[0];
    }, RangeError);
    assert.equal(book.getWorksheet(), sheet);
    assert.equal(sheet.getCell('A1'), held);
  }
  const ordinary = writtenModel({ numFmtId: 2, numFmt: '0.00' });
  ordinary.worksheets[0].rows[0].cells[0].style = { numFmtId: 2, numFmt: '0.00' };
  assert.throws(() => {
    book.model = ordinary;
  }, /format id/i);
  assert.equal(book.getWorksheet(), sheet);
  assert.equal(held.value, 'held');
  const locale = writtenModel({ numFmtId: 5, font: { bold: true } });
  book.model = locale;
  const rule = book.getWorksheet().conditionalFormattings[0].rules[0];
  assert.equal(rule.style.numFmt, undefined);
  assert.equal(rule.style.font.bold, true);
});

test('whole axis ranges and number formats reload like ExcelJS and write again', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const numFmt = '#,##0.000,\\K';
  sheet.addConditionalFormatting({
    ref: 'A:A 2:3',
    rules: [{ type: 'cellIs', operator: 'greaterThan', formulae: [1], style: { numFmt } }],
  });
  let current = book;
  for (let pass = 0; pass < 2; pass++) {
    current = await new Workbook().xlsx.load(await current.xlsx.writeBuffer());
    const [{ ref, rules }] = current.getWorksheet().conditionalFormattings;
    assert.equal(ref, 'A1:A1048576 A2:XFD3');
    assert.deepEqual(rules[0].style.numFmt, { id: 164, formatCode: numFmt });
    const copy = new Workbook();
    copy.model = current.model;
    current = copy;
  }
});

test('a loaded rule style assigned to a cell, row or column leaves a format string', async () => {
  const book = new Workbook();
  book.addWorksheet().addConditionalFormatting({
    ref: 'A1',
    rules: [{ type: 'expression', formulae: ['1'], style: { numFmt: '0.00%' } }],
  });
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const sheet = loaded.getWorksheet();
  const { style } = sheet.conditionalFormattings[0].rules[0];
  for (const owner of [sheet.getCell('B1'), sheet.getRow(3), sheet.getColumn(4)]) {
    owner.style = style;
    assert.equal(owner.numFmt, '0.00%');
  }
  assert.deepEqual(style.numFmt, { id: 10, formatCode: '0.00%' });
});

// Excel keeps rules that refer to another sheet in this block in some files.
const x14Groups = (groups) =>
  '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ' +
  'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
  '<x14:conditionalFormattings>' +
  groups
    .map(
      ([ref, rules]) =>
        '<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
        `${rules}<xm:sqref>${ref}</xm:sqref></x14:conditionalFormatting>`,
    )
    .join('') +
  '</x14:conditionalFormattings></ext></extLst>';
const x14Rule = (attrs, formulae, extra = '') =>
  `<x14:cfRule ${attrs} id="{00000000-0000-4000-8000-000000000009}">` +
  formulae.map((text) => `<xm:f>${text}</xm:f>`).join('') +
  extra +
  '</x14:cfRule>';
const dxf =
  '<x14:dxf><font><b/><color rgb="FF9C0006"/></font>' +
  '<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></x14:dxf>';

test('formula rules in the extension block load with their formats and save again', async () => {
  const book = new Workbook();
  book
    .addWorksheet('Entry')
    .addConditionalFormatting({ ref: 'A1:A3', rules: [{ type: 'expression', formulae: ['1'] }] });
  book.addWorksheet('Lists');
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(
    strFromU8(files[path]).replace(
      '</worksheet>',
      x14Groups([
        [
          'A1:A3',
          // The same priority on the same range is the ordinary rule once more.
          x14Rule('type="expression" priority="1"', ['Lists!$A$9']) +
            x14Rule('type="expression" priority="2" stopIfTrue="1"', ['Lists!$A$1&gt;0'], dxf),
        ],
        [
          'B1:B3',
          x14Rule('type="cellIs" priority="3" operator="between"', ['Lists!$A$1', 'Lists!$A$2']) +
            x14Rule('type="containsText" priority="4" operator="containsText"', [
              'NOT(ISERROR(SEARCH(Lists!$A$1,B1)))',
              'Lists!$A$1',
            ]),
        ],
        [
          'C1:C3',
          '<x14:cfRule type="colorScale" priority="5" id="{00000000-0000-4000-8000-000000000010}">' +
            '<x14:colorScale><x14:cfvo type="num"><xm:f>Lists!$A$1</xm:f></x14:cfvo>' +
            '<x14:cfvo type="max"/><x14:color rgb="FFFF0000"/><x14:color rgb="FF00FF00"/>' +
            '</x14:colorScale></x14:cfRule>' +
            '<x14:cfRule type="dataBar" priority="6" id="{00000000-0000-4000-8000-000000000011}">' +
            '<x14:dataBar><x14:cfvo type="num"><xm:f>Lists!$A$1</xm:f></x14:cfvo>' +
            '<x14:cfvo type="autoMax"/><x14:fillColor rgb="FF112233"/></x14:dataBar></x14:cfRule>',
        ],
      ]) + '</worksheet>',
    ),
  );
  const bytes = zipSync(files);
  const check = (tab) => {
    const rules = Object.fromEntries(
      tab.conditionalFormattings.flatMap(({ ref, rules }) =>
        rules.map((rule) => [rule.priority, { ref, ...rule }]),
      ),
    );
    assert.deepEqual(Object.keys(rules), ['1', '2', '3', '4', '5', '6']);
    assert.deepEqual(rules[1].formulae, ['1']);
    assert.deepEqual(rules[2].formulae, ['Lists!$A$1>0']);
    assert.equal(rules[2].stopIfTrue, true);
    assert.equal(rules[2].style.font.bold, true);
    assert.equal(rules[2].style.fill.bgColor.argb, 'FFFFC7CE');
    assert.deepEqual(rules[3].formulae, ['Lists!$A$1', 'Lists!$A$2']);
    assert.equal(rules[3].operator, 'between');
    assert.deepEqual(rules[4].formulae, ['NOT(ISERROR(SEARCH(Lists!$A$1,B1)))']);
    assert.equal(rules[5].cfvo[0].value, 'Lists!$A$1');
    assert.equal(rules[5].color.length, 2);
    assert.equal(rules[6].cfvo[0].value, 'Lists!$A$1');
    assert.equal(rules[6].color.argb, 'FF112233');
  };
  const loaded = await new Workbook().xlsx.load(bytes);
  check(loaded.getWorksheet('Entry'));
  check((await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer())).getWorksheet('Entry'));
  for (const [key, value] of [
    ['maxConditionalRules', 6],
    ['maxConditionalRanges', 3],
  ])
    await assert.rejects(new Workbook().xlsx.load(bytes, { limits: { [key]: value } }), {
      limit: key,
    });
});

const sheetXml = (bytes) => strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);

test('every rule type of the file format loads and saves unchanged', async () => {
  const formula = (text) => `<formula>${text}</formula>`;
  const rules = [
    ['type="expression"', formula('A1&gt;0')],
    ['type="cellIs" operator="greaterThan"', formula('1')],
    [
      'type="colorScale"',
      '<colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale>',
    ],
    [
      'type="dataBar"',
      '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>',
    ],
    [
      'type="iconSet"',
      '<iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>',
    ],
    ['type="top10" rank="3" percent="1" bottom="1"', ''],
    ['type="uniqueValues"', ''],
    ['type="duplicateValues"', ''],
    ['type="containsText" operator="containsText" text="a"', formula('SEARCH("a",A1)')],
    ['type="notContainsText" operator="notContains" text="a"', formula('ISERROR(A1)')],
    ['type="beginsWith" operator="beginsWith" text="a"', formula('LEFT(A1,1)="a"')],
    ['type="endsWith" operator="endsWith" text="a"', formula('RIGHT(A1,1)="a"')],
    ['type="containsBlanks"', formula('LEN(TRIM(A1))=0')],
    ['type="notContainsBlanks"', formula('LEN(TRIM(A1))&gt;0')],
    ['type="containsErrors"', formula('ISERROR(A1)')],
    ['type="notContainsErrors"', formula('NOT(ISERROR(A1))')],
    ['type="timePeriod" timePeriod="today"', formula('FLOOR(A1,1)=TODAY()')],
    ['type="aboveAverage" aboveAverage="0" equalAverage="1"', ''],
    ['type="aboveAverage" aboveAverage="1" stdDev="2"', ''],
  ];
  const book = new Workbook();
  book
    .addWorksheet()
    .addConditionalFormatting({ ref: 'A1:A3', rules: [{ type: 'expression', formulae: ['1'] }] });
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const source =
    '<conditionalFormatting sqref="A1:A3">' +
    rules
      .map(([attrs, body], i) => `<cfRule ${attrs} priority="${i + 1}">${body}</cfRule>`)
      .join('') +
    '</conditionalFormatting>';
  files[path] = strToU8(
    strFromU8(files[path]).replace(
      /<conditionalFormatting .*<\/conditionalFormatting>/,
      () => source,
    ),
  );
  const loaded = await new Workbook().xlsx.load(zipSync(files));
  const saved = await loaded.xlsx.writeBuffer();
  const xml = sheetXml(saved);
  for (const [i, [attrs]] of rules.entries()) {
    const tag = xml.match(new RegExp(`<cfRule [^>]*priority="${i + 1}"[^>]*>`))?.[0];
    assert.ok(tag, attrs);
    // The bar and icon defaults may add attributes to their own elements only.
    for (const attr of attrs.split(' ')) assert.ok(tag.includes(attr), `${attr} in ${tag}`);
  }
  for (const [, body] of rules.filter(([, body]) => body.startsWith('<formula>')))
    assert.ok(xml.includes(body.replaceAll('"', '&quot;')) || xml.includes(body), body);
  const again = await new Workbook().xlsx.load(saved);
  assert.deepEqual(
    again.getWorksheet().conditionalFormattings,
    loaded.getWorksheet().conditionalFormattings,
  );
});

test('new text, duplicate and average rules are written with their formulas', async () => {
  const book = new Workbook();
  book.addWorksheet().addConditionalFormatting({
    ref: 'B2:B9',
    rules: [
      { type: 'containsText', operator: 'notContainsText', text: 'a"b' },
      { type: 'containsText', operator: 'beginsWith', text: 'ab' },
      { type: 'containsText', operator: 'endsWith', text: 'ab' },
      { type: 'duplicateValues' },
      { type: 'uniqueValues' },
      { type: 'aboveAverage', aboveAverage: false, equalAverage: true, stdDev: 1 },
    ],
  });
  const xml = sheetXml(await book.xlsx.writeBuffer()).replaceAll('&quot;', '"');
  for (const part of [
    'type="notContainsText" priority="1" operator="notContains" text="a&quot;b"'.replaceAll(
      '&quot;',
      '"',
    ),
    '<formula>ISERROR(SEARCH("a""b",B2))</formula>',
    'type="beginsWith" priority="2" operator="beginsWith" text="ab"><formula>LEFT(B2,2)="ab"</formula>',
    'type="endsWith" priority="3" operator="endsWith" text="ab"><formula>RIGHT(B2,2)="ab"</formula>',
    '<cfRule type="duplicateValues" priority="4"></cfRule>',
    '<cfRule type="uniqueValues" priority="5"></cfRule>',
    'type="aboveAverage" priority="6" aboveAverage="0" equalAverage="1" stdDev="1"',
  ])
    assert.ok(xml.includes(part), part);
  const sheet = book.getWorksheet();
  sheet.conditionalFormattings[0].rules = [{ type: 'containsText', operator: 'endsWith' }];
  await assert.rejects(book.xlsx.writeBuffer(), /Missing conditional text/);
});

test('font flags of rule formats keep on, off and not set', async () => {
  const book = new Workbook();
  book.addWorksheet().addConditionalFormatting({
    ref: 'A1',
    rules: [
      {
        type: 'expression',
        formulae: ['1'],
        style: { font: { bold: false, italic: false, strike: false, underline: false } },
      },
      {
        type: 'expression',
        formulae: ['1'],
        style: { font: { bold: true, outline: false, shadow: false, extend: true } },
      },
    ],
  });
  let current = book;
  for (let pass = 0; pass < 2; pass++) {
    const bytes = await current.xlsx.writeBuffer();
    const styles = strFromU8(unzipSync(bytes)['xl/styles.xml']);
    assert.ok(
      styles.includes('<font><b val="0"/><i val="0"/><strike val="0"/><u val="none"/></font>'),
      styles,
    );
    assert.ok(
      styles.includes('<font><b/><extend/><outline val="0"/><shadow val="0"/></font>'),
      styles,
    );
    current = await new Workbook().xlsx.load(bytes);
    const [first, second] = current.getWorksheet().conditionalFormattings[0].rules;
    assert.deepEqual(first.style.font, {
      bold: false,
      italic: false,
      strike: false,
      underline: 'none',
    });
    assert.deepEqual(second.style.font, {
      bold: true,
      outline: false,
      shadow: false,
      extend: true,
    });
  }
});

test('a leading equals sign is removed from conditional formulas and thresholds', async () => {
  const book = new Workbook();
  book.addWorksheet().addConditionalFormatting({
    ref: 'A1:A3',
    rules: [
      { type: 'expression', formulae: ['=A1>1'] },
      { type: 'cellIs', operator: 'between', formulae: ['= $B$1', '=$B$2'] },
      {
        type: 'colorScale',
        cfvo: [
          { type: 'num', value: '=$B$1' },
          { type: 'formula', value: '=MAX($A:$A)' },
        ],
        color: [{ argb: 'FFFF0000' }, { argb: 'FF00FF00' }],
      },
      { type: 'dataBar', cfvo: [{ type: 'formula', value: '=$B$1' }, { type: 'max' }] },
    ],
  });
  const xml = sheetXml(await book.xlsx.writeBuffer());
  for (const part of [
    '<formula>A1&gt;1</formula>',
    '<formula>$B$1</formula><formula>$B$2</formula>',
    '<cfvo type="num" val="$B$1"/><cfvo type="formula" val="MAX($A:$A)"/>',
    '<cfvo type="formula" val="$B$1"/>',
    '<xm:f>$B$1</xm:f>',
  ])
    assert.ok(xml.includes(part), part);
  assert.throws(
    () =>
      book
        .getWorksheet()
        .addConditionalFormatting({ ref: 'A1', rules: [{ type: 'expression', formulae: ['='] }] }),
    /Invalid conditional formula/,
  );
});

test('extra formulas and numeric search texts are taken as ExcelJS takes them', async () => {
  const book = new Workbook();
  book.addWorksheet().addConditionalFormatting({
    ref: 'A1:A3',
    rules: [
      { type: 'expression', formulae: ['A1>1', 'A1>2'] },
      { type: 'containsText', operator: 'containsText', text: 5 },
      { type: 'containsText', operator: 'containsBlanks', formulae: ['A1=""', 'A1'] },
      { type: 'timePeriod', timePeriod: 'today', formulae: ['A1=TODAY()', 'A1'] },
    ],
  });
  const bytes = await book.xlsx.writeBuffer();
  const xml = sheetXml(bytes);
  assert.equal(xml.split('<formula>').length - 1, 4);
  assert.ok(xml.includes('<formula>A1&gt;1</formula>'), xml);
  assert.ok(xml.includes('text="5"><formula>NOT(ISERROR(SEARCH("5",A1)))'), xml);
  const files = unzipSync(bytes);
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(xml.replace('</formula>', '</formula><formula>A1&gt;2</formula>'));
  const loaded = await new Workbook().xlsx.load(zipSync(files));
  const [first] = loaded.getWorksheet().conditionalFormattings[0].rules;
  assert.deepEqual(first.formulae, ['A1>1']);
  assert.throws(
    () =>
      book
        .getWorksheet()
        .addConditionalFormatting({ ref: 'A1', rules: [{ type: 'expression', formulae: [] }] }),
    /formula count/,
  );
});

test('a conditional format keeps more areas than the text of a cell could hold', async () => {
  const book = new Workbook();
  const areas = Array.from({ length: 7000 }, (_, i) => `A${2 * i + 1}`);
  const group = {
    ref: areas.join(' '),
    rules: [{ type: 'expression', formulae: ['A1>0'], style }],
  };
  assert.ok(group.ref.length > 32_767);
  book.addWorksheet('Areas').addConditionalFormatting(group);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const [loaded] = copy.getWorksheet().conditionalFormattings;
  assert.equal(loaded.ref, group.ref);
  assert.deepEqual(loaded.rules[0].formulae, ['A1>0']);
  for (const ref of [undefined, null, 5])
    assert.throws(() => copy.getWorksheet().addConditionalFormatting({ ...group, ref }), TypeError);
});
