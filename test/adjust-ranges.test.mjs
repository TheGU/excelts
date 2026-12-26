import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelTS from '../lib/index.js';

const { Workbook } = ExcelTS;

const book = (...names) => {
  const workbook = new Workbook();
  workbook.adjustReferences = true;
  return [workbook, ...names.map((name) => workbook.addWorksheet(name))];
};
const reload = async (workbook) => {
  const copy = new Workbook();
  await copy.xlsx.load(await workbook.xlsx.writeBuffer());
  return copy;
};
const fill = { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFF0000' } };
const expression = (...formulae) => ({ type: 'expression', formulae, style: { fill } });
const format = (sheet, ref, ...rules) => sheet.addConditionalFormatting({ ref, rules });
/** Each entry as its range and the formulas of its rules. */
const formats = (sheet) =>
  sheet.conditionalFormattings.map(({ ref, rules }) => [
    ref,
    ...rules.map((rule) => rule.formulae?.join() ?? rule.cfvo?.map((stop) => stop.value).join()),
  ]);
const rules = (sheet) =>
  Object.fromEntries(
    Object.entries(sheet.dataValidations.model).map(([key, rule]) => [key, rule?.formulae]),
  );
const list = (formula) => ({ type: 'list', formulae: [formula] });
const custom = (formula) => ({ type: 'custom', formulae: [formula] });

test('conditional formats move with their range and their references', async () => {
  const [workbook, sheet, other] = book('Data', 'Other');
  format(sheet, 'A3:C10', expression('$A3>$F$1'));
  format(sheet, 'E5', expression('Other!A5=1'));
  format(sheet, 'A:B 2:3', expression('A1=0'));
  format(other, 'A1:A9', expression('Data!$B$8>A1'));
  sheet.insertRows(5, [[], []]);
  assert.deepEqual(formats(sheet), [
    ['A3:C12', '$A3>$F$1'],
    ['E7', 'Other!A5=1'],
    ['A:B 2:3', 'A1=0'],
  ]);
  assert.deepEqual(formats(other), [['A1:A9', 'Data!$B$10>A1']]);
  sheet.spliceRows(1, 7);
  assert.deepEqual(formats(sheet), [
    ['A1:C5', '$A1>#REF!'],
    ['A:B', 'A1=0'],
  ]);
  assert.deepEqual(formats((await reload(workbook)).getWorksheet('Other')), [
    ['A1:A9', 'Data!$B$3>A1'],
  ]);
});

test('column edits move conditional formats', () => {
  const [, sheet] = book('Data');
  format(sheet, 'B2:D9', expression('$B2>C$1'));
  format(sheet, 'C:C', expression('C1=0'));
  format(sheet, '1:2', expression('A1=0'));
  sheet.spliceColumns(1, 0, []);
  assert.deepEqual(formats(sheet), [
    ['C2:E9', '$C2>D$1'],
    ['D:D', 'D1=0'],
    ['1:2', 'A1=0'],
  ]);
  sheet.spliceColumns(3, 2);
  assert.deepEqual(formats(sheet), [
    ['C2:C9', '#REF!>D$1'],
    ['1:2', 'A1=0'],
  ]);
});

test('a rule splits where its cells no longer share one relative formula', () => {
  const [, sheet] = book('Data');
  format(sheet, 'A2:A10', expression('A2=A1'));
  sheet.insertRow(5, []);
  // Row 6 still compares itself with row 4. The new row repeats the row above it.
  assert.deepEqual(formats(sheet), [
    ['A2:A5 A7:A11', 'A2=A1'],
    ['A6', 'A6=A4'],
  ]);
  const [, second] = book('Data');
  format(second, 'A2:A10', expression('A2=A1'));
  second.spliceRows(5, 1);
  assert.deepEqual(formats(second), [
    ['A2:A4 A6:A9', 'A2=A1'],
    ['A5', 'A5=#REF!'],
  ]);
});

test('a rule about its own row and fixed cells never splits', () => {
  const [, sheet] = book('Data');
  format(sheet, 'A2:F100', expression('AND($B2>$H$1,SUM($A2:$C2)<COUNT($H$1:$H$50),$B:$B)'));
  for (const at of [2, 20, 60, 101]) sheet.insertRow(at, []);
  sheet.spliceRows(30, 5);
  assert.deepEqual(formats(sheet), [
    ['A3:F99', 'AND($B3>$H$1,SUM($A3:$C3)<COUNT($H$1:$H$47),$B:$B)'],
  ]);
});

test('a clamped range takes one part for each deleted line', () => {
  const [, sheet] = book('Data');
  format(sheet, 'B1:B10', expression('SUM(A1:A4)>0'));
  sheet.spliceRows(5, 2);
  // Rows 2 to 4 read a deleted row. Only their ranges are shorter now.
  assert.deepEqual(formats(sheet), [
    ['B1 B5:B8', 'SUM(A1:A4)>0'],
    ['B2', 'SUM(A2:A4)>0'],
    ['B3:B4', 'SUM(A3:A4)>0'],
  ]);
});

test('only the rule that splits leaves its entry, and its parts keep the rest', () => {
  const [, sheet] = book('Data');
  const first = { ...expression('A2=A1'), stopIfTrue: true };
  const second = expression('$A2>1');
  const third = expression('A2<A1');
  format(sheet, 'A2:A9', first, second, third);
  sheet.insertRow(4, []);
  assert.deepEqual(formats(sheet), [
    ['A2:A10', '$A2>1'],
    ['A2:A4 A6:A10', 'A2=A1'],
    ['A5', 'A5=A3'],
    ['A2:A4 A6:A10', 'A2<A1'],
    ['A5', 'A5<A3'],
  ]);
  const parts = sheet.conditionalFormattings.map((group) => group.rules[0]);
  // The rules keep their order, so the parts share the priority of their rule.
  assert.deepEqual(
    parts.map((rule) => rule.priority),
    [2, 1, 1, 3, 3],
  );
  assert.deepEqual(
    parts.map((rule) => rule.stopIfTrue),
    [undefined, true, true, undefined, undefined],
  );
  assert.ok(parts.every((rule) => rule.style.fill === fill));
  assert.equal(parts[0], second);
  assert.deepEqual(first.formulae, ['A2=A1']);
});

test('rules about a whole range stay one record', () => {
  const [, sheet] = book('Data');
  const stops = [
    { type: 'min' },
    { type: 'formula', value: '$A$8' },
    { type: 'num', value: 'A1*2' },
  ];
  format(
    sheet,
    'A2:A9',
    {
      type: 'colorScale',
      cfvo: stops,
      color: [{ argb: 'FFFF0000' }, { argb: 'FFFFFF00' }, { argb: 'FF00FF00' }],
    },
    { type: 'top10', rank: 3, style: { fill } },
    { type: 'duplicateValues', style: { fill } },
    { type: 'aboveAverage', style: { fill } },
  );
  sheet.insertRow(5, []);
  assert.deepEqual(formats(sheet), [['A2:A10', ',$A$9,A1*2', undefined, undefined, undefined]]);
  sheet.spliceRows(1, 2);
  assert.deepEqual(formats(sheet), [['A1:A8', ',$A$7,#REF!*2', undefined, undefined, undefined]]);
  assert.equal(stops[1].value, '$A$8');
});

test('a derived text rule follows its range without a formula of its own', () => {
  const [, sheet] = book('Data');
  format(sheet, 'A2:A9', {
    type: 'containsText',
    operator: 'containsText',
    text: 'A1',
    style: { fill },
  });
  sheet.insertRow(5, []);
  assert.deepEqual(formats(sheet), [['A2:A10', undefined]]);
});

test('several areas count from their leftmost and then topmost cell', () => {
  const [, sheet] = book('Data');
  format(sheet, 'C1:C5 A3:A7', expression('A3=1'));
  format(sheet, 'A1:A5 C1:C5', expression('A1=$E1'));
  sheet.spliceRows(3, 1);
  // Row 3 of the first area is gone, and A4 is the first cell now.
  assert.deepEqual(formats(sheet), [
    ['C1:C4 A3:A6', 'A3=1'],
    ['A1:A4 C1:C4', 'A1=$E1'],
  ]);
  sheet.spliceColumns(1, 1);
  assert.deepEqual(formats(sheet), [
    ['B1:B4', 'B1=1'],
    ['B1:B4', 'B1=$D1'],
  ]);
});

test('a reference that is deleted completely is lost for every cell', () => {
  const [, sheet, other] = book('Data', 'Other');
  format(sheet, 'A1:A5', expression('COUNTIF($C$10:$C$12,A1)+SUM(D10:D12)'));
  format(other, 'A1:A5', expression('SUM(Data!$C$10:$C$12)'));
  sheet.spliceRows(10, 3);
  assert.deepEqual(formats(sheet), [
    ['A1', 'COUNTIF(#REF!,A1)+SUM(#REF!)'],
    ['A2', 'COUNTIF(#REF!,A2)+SUM(D10:D10)'],
    ['A3', 'COUNTIF(#REF!,A3)+SUM(D10:D11)'],
    ['A4:A5', 'COUNTIF(#REF!,A4)+SUM(D10:D12)'],
  ]);
  assert.deepEqual(formats(other), [['A1:A5', 'SUM(Data!#REF!)']]);
});

test('a relative reference above the first row keeps its distance', () => {
  // A rule stores distances, so the row above row 1 is written as the last one.
  const [, sheet] = book('Data');
  format(sheet, 'A1:A9', expression('A1=A1048576'));
  sheet.spliceRows(1, 0, []);
  assert.deepEqual(formats(sheet), [['A2:A10', 'A2=A1']]);
  // The other cells of this rule keep the cells of the other sheet.
  const [, second] = book('Data', 'Other');
  format(second, 'A1:A9', expression('Other!A1048576=1'));
  second.insertRow(1, []);
  assert.deepEqual(formats(second), [
    ['A2', 'Other!A1=1'],
    ['A3:A10', 'Other!A1=1'],
  ]);
  const [, third] = book('Data', 'Other');
  format(third, 'A1048574:A1048576', expression('Other!A1048575=1'));
  third.spliceRows(1, 1);
  assert.deepEqual(formats(third), [
    ['A1048573:A1048574', 'Other!A1048575=1'],
    ['A1048575', 'Other!A1048576=1'],
  ]);
});

test('a range down to the last row differs where it covers the whole column', () => {
  const [, sheet] = book('Data');
  format(sheet, 'A1:A9', expression('COUNTA(B1:B$1048576)=0'));
  sheet.insertRow(1, []);
  assert.deepEqual(formats(sheet), [
    ['A2', 'COUNTA(B1:B$1048576)=0'],
    ['A3:A10', 'COUNTA(B3:B$1048576)=0'],
  ]);
});

test('an edit does not change records that a caller shares between sheets', () => {
  const [, sheet, other] = book('Data', 'Other');
  const rule = expression('$A5>1');
  const group = { ref: 'A5:A9', rules: [rule] };
  sheet.conditionalFormattings = [group];
  other.conditionalFormattings = sheet.conditionalFormattings;
  other.pageSetup = sheet.pageSetup;
  sheet.pageSetup.printArea = 'A1:B9';
  sheet.dataValidations.add('B5', custom('B5>0'));
  other.dataValidations = sheet.dataValidations;
  sheet.insertRow(1, []);
  assert.deepEqual(formats(sheet), [['A6:A10', '$A6>1']]);
  assert.deepEqual(formats(other), [['A5:A9', '$A5>1']]);
  assert.deepEqual([group.ref, rule.formulae], ['A5:A9', ['$A5>1']]);
  assert.deepEqual([sheet.pageSetup.printArea, other.pageSetup.printArea], ['A2:B10', 'A1:B9']);
  assert.deepEqual(rules(sheet), { B6: ['B6>0'] });
  assert.deepEqual(rules(other), { B5: ['B5>0'] });
});

test('validation rules move with their cells and their references', async () => {
  const [workbook, sheet, other] = book('Data', 'Other');
  sheet.dataValidations.add('B2:B9', list('$D$2:$D$9'));
  sheet.dataValidations.add('C5', custom('C5>B5'));
  sheet.dataValidations.add('E1', {
    type: 'whole',
    operator: 'between',
    formulae: [1, 'Data!$D$9'],
  });
  other.dataValidations.add('A1:A3', list('Data!$D$2:$D$9'));
  const held = sheet.dataValidations;
  const rule = sheet.dataValidations.find('B3');
  sheet.insertRow(4, []);
  assert.equal(sheet.dataValidations, held);
  assert.deepEqual(rules(sheet), {
    'B2:B10': ['$D$2:$D$10'],
    C6: ['C6>B6'],
    E1: [1, 'Data!$D$10'],
  });
  assert.deepEqual(rules(other), { 'A1:A3': ['Data!$D$2:$D$10'] });
  assert.deepEqual(rule.formulae, ['$D$2:$D$9']);
  sheet.spliceRows(5, 2);
  sheet.spliceColumns(2, 1);
  assert.deepEqual(rules(sheet), { D1: [1, 'Data!$C$8'] });
  const copy = await reload(workbook);
  assert.deepEqual(rules(copy.getWorksheet('Other')), { 'A1:A3': ['Data!$C$2:$C$8'] });
});

test('a validation splits like a conditional format, and constant rules do not', async () => {
  const [workbook, sheet] = book('Data');
  sheet.dataValidations.add('A2:A10', custom('A2>A1'));
  const constant = list('"a,b"');
  sheet.dataValidations.add('B2:B10', constant);
  sheet.insertRow(5, []);
  const expected = { 'A2:A5': ['A2>A1'], 'A7:A11': ['A7>A6'], A6: ['A6>A4'], 'B2:B11': ['"a,b"'] };
  assert.deepEqual(Object.keys(rules(sheet)).sort(), Object.keys(expected).sort());
  assert.equal(sheet.dataValidations.find('B2'), constant);
  const copy = (await reload(workbook)).getWorksheet('Data');
  const plain = Object.fromEntries(
    Object.entries(copy.model.dataValidations).map(([key, rule]) => [key, rule.formulae]),
  );
  assert.deepEqual(plain, expected);
});

test('a validation of a merged cell follows the merge', () => {
  const [, sheet] = book('Data');
  sheet.mergeCells('A5:A7');
  sheet.dataValidations.add('A5', custom('A5>A1'));
  sheet.mergeCells('C5:C7');
  sheet.dataValidations.add('C5:C7', list('$A$1:$A$9'));
  sheet.spliceRows(5, 1);
  assert.deepEqual(rules(sheet), { A5: ['A5>A1'], 'C5:C6': ['$A$1:$A$8'] });
});

test('a filter keeps the criteria of the columns that remain', async () => {
  const [workbook, sheet] = book('Data');
  sheet.autoFilter = 'B2:E9';
  sheet.model = {
    ...sheet.model,
    autoFilterCriteria: {
      ref: 'B2:E9',
      filterMode: true,
      columns: [
        { colId: 0, filters: { values: ['Pen'] } },
        { colId: 2, filters: { values: ['Pad'] } },
      ],
      sortState: {
        ref: 'B3:E9',
        conditions: [{ ref: 'B3:B9' }, { ref: 'D3:D9', descending: true }],
      },
    },
  };
  const state = () => {
    const { autoFilter, autoFilterCriteria: criteria } = sheet.model;
    return [
      autoFilter,
      criteria?.ref,
      criteria?.columns.map(({ colId, filters }) => [colId, ...filters.values]),
      criteria?.sortState && [
        criteria.sortState.ref,
        ...criteria.sortState.conditions.map(({ ref }) => ref),
      ],
    ];
  };
  sheet.insertRow(5, []);
  sheet.spliceColumns(3, 0, []);
  assert.deepEqual(state(), [
    'B2:F10',
    'B2:F10',
    [
      [0, 'Pen'],
      [3, 'Pad'],
    ],
    ['B3:F10', 'B3:B10', 'E3:E10'],
  ]);
  sheet.spliceColumns(1, 2);
  assert.deepEqual(state(), ['A2:D10', 'A2:D10', [[2, 'Pad']], ['A3:D10', 'C3:C10']]);
  const copy = (await reload(workbook)).getWorksheet('Data').model;
  assert.deepEqual(copy.autoFilterCriteria.columns, sheet.model.autoFilterCriteria.columns);
  sheet.spliceColumns(3, 1);
  assert.deepEqual(state(), ['A2:C10', 'A2:C10', [], undefined]);
  assert.equal(sheet.model.autoFilterCriteria.filterMode, undefined);
  sheet.spliceRows(1, 12);
  assert.deepEqual(state(), [null, undefined, undefined, undefined]);
});

test('a filter given as two points keeps that form', () => {
  const [, sheet] = book('Data');
  const autoFilter = { from: { row: 1, column: 1 }, to: 'D8' };
  sheet.autoFilter = autoFilter;
  sheet.insertRow(1, []);
  assert.deepEqual(sheet.autoFilter, { from: { row: 2, column: 1 }, to: 'D9' });
  assert.deepEqual(autoFilter, { from: { row: 1, column: 1 }, to: 'D8' });
});

test('print ranges, page breaks and ignored errors follow', () => {
  const [, sheet] = book('Data');
  sheet.pageSetup.printArea = 'A1:C9&&E5:F6&&12:14';
  sheet.pageSetup.printTitlesRow = '2:3';
  sheet.pageSetup.printTitlesColumn = 'A:B';
  const page = sheet.pageSetup;
  sheet.getRow(4).addPageBreak();
  sheet.getRow(8).addPageBreak(2, 5);
  sheet.ignoredErrors = [
    { ref: 'A1:A9 C5', numberStoredAsText: true },
    { ref: 'D5:D6', formula: true },
  ];
  sheet.insertRow(3, []);
  assert.equal(sheet.pageSetup, page);
  assert.equal(page.printArea, 'A1:C10&&E6:F7&&13:15');
  assert.deepEqual([page.printTitlesRow, page.printTitlesColumn], ['2:4', 'A:B']);
  assert.deepEqual(
    sheet.rowBreaks.map((item) => item.id),
    [5, 9],
  );
  sheet.spliceRows(6, 2);
  // The first break was above row 6.
  assert.deepEqual(
    sheet.rowBreaks.map((item) => item.id),
    [7],
  );
  assert.equal(page.printArea, 'A1:C8&&11:13');
  assert.deepEqual(sheet.ignoredErrors, [{ ref: 'A1:A8', numberStoredAsText: true }]);
  sheet.spliceColumns(1, 2);
  assert.equal(page.printArea, 'A1:A8&&11:13');
  assert.equal('printTitlesColumn' in page, false);
  assert.deepEqual(sheet.ignoredErrors, []);
  sheet.spliceRows(1, 20);
  assert.equal('printArea' in page || 'printTitlesRow' in page, false);
  assert.deepEqual(sheet.rowBreaks, []);
});

test('column edits move the columns of a page break', () => {
  const [, sheet] = book('Data');
  sheet.getRow(8).addPageBreak(2, 5);
  sheet.getRow(9).addPageBreak();
  const columns = () => sheet.rowBreaks.map(({ id, min, max }) => [id, min, max]);
  const before = columns();
  sheet.spliceColumns(1, 0, []);
  assert.deepEqual(columns(), [[8, before[0][1] + 1, before[0][2] + 1], before[1]]);
});

test('ranges of names grow with an insertion', () => {
  const [workbook, sheet, other] = book('Data', 'Other');
  const { definedNames } = workbook;
  definedNames.add('Data!$A$2:$B$9', 'area');
  definedNames.add('Data!$C$5', 'cell');
  definedNames.add('Other!$A$5', 'other');
  sheet.insertRow(5, []);
  assert.deepEqual(definedNames.getRanges('area').ranges, ['Data!$A$2:$B$10']);
  assert.deepEqual(definedNames.getRanges('cell').ranges, ['Data!$C$6']);
  assert.deepEqual(definedNames.getRanges('other').ranges, ['Other!$A$5']);
  assert.deepEqual(definedNames.getNames('Data!A5'), ['area']);
  // A replaced row keeps its names.
  sheet.spliceRows(6, 1, ['x']);
  assert.deepEqual(definedNames.getRanges('cell').ranges, ['Data!$C$6']);
  sheet.spliceRows(6, 1);
  assert.deepEqual(definedNames.getRanges('cell').ranges, []);
  sheet.spliceColumns(2, 0, []);
  assert.deepEqual(definedNames.getRanges('area').ranges, ['Data!$A$2:$C$9']);
  assert.equal(other.name, 'Other');
});

test('ranges end at the edge of the sheet', () => {
  const [workbook, sheet] = book('Data');
  format(sheet, 'A5:A1048576', expression('$A5=1'));
  format(sheet, 'B1048570:B1048576', expression('1=1'));
  sheet.dataValidations.add('C1:C1048576', custom('C1>0'));
  workbook.definedNames.add('Data!$D$9:$D$1048576', 'tail');
  sheet.insertRows(
    2,
    Array.from({ length: 7 }, () => []),
  );
  assert.deepEqual(formats(sheet), [['A12:A1048576', '$A12=1']]);
  assert.deepEqual(rules(sheet), { 'C1:C1048576': ['C1>0'] });
  assert.deepEqual(workbook.definedNames.getRanges('tail').ranges, ['Data!$D$16:$D$1048576']);
});

test('without the setting ranges and rules stay as they are', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  format(sheet, 'A2:A9', expression('A2=A1'));
  sheet.dataValidations.add('B5', custom('B5>0'));
  sheet.autoFilter = 'A1:B9';
  sheet.pageSetup.printArea = 'A1:B9';
  workbook.definedNames.add('Data!$A$2:$A$9', 'area');
  sheet.insertRow(5, []);
  assert.deepEqual(formats(sheet), [['A2:A9', 'A2=A1']]);
  assert.deepEqual(rules(sheet), { B5: ['B5>0'] });
  assert.deepEqual([sheet.autoFilter, sheet.pageSetup.printArea], ['A1:B9', 'A1:B9']);
  assert.deepEqual(workbook.definedNames.getRanges('area').ranges.length, 2);
});

test('an edit that a rule refuses changes nothing', () => {
  const [, sheet, other] = book('Data', 'Other');
  sheet.getCell('A9').value = { formula: 'A8' };
  format(sheet, 'A5:A9', expression('A5=1'));
  sheet.dataValidations.add('B9', custom('B9>0'));
  const long = `"${'x'.repeat(3990)}"&"${'y'.repeat(4000)}"&` + 'Data!A9&'.repeat(23) + 'Data!A9';
  format(other, 'A1', expression(long));
  const before = JSON.stringify([sheet.model, other.model]);
  assert.ok(long.length <= 8192 && long.length + 24 > 8192, String(long.length));
  assert.throws(() => sheet.insertRow(1, []), RangeError);
  assert.equal(JSON.stringify([sheet.model, other.model]), before);
});

test('a rule in several entries keeps one priority when its copies differ', () => {
  const [, sheet] = book('Data');
  const rule = Object.freeze(expression('A2=$D$9'));
  const between = expression('$C2>1');
  format(sheet, 'A2:A9', rule);
  format(sheet, 'A2:B9', between);
  format(sheet, 'B2:B9', rule);
  sheet.insertRow(5, []);
  assert.deepEqual(
    sheet.conditionalFormattings.map(({ rules: [item] }) => [item.formulae[0], item.priority]),
    [
      ['A2=$D$10', 1],
      ['$C2>1', 2],
      ['A2=$D$10', 1],
    ],
  );
  assert.equal(rule.priority, undefined);
});

test('a validation copied from another cell counts from its new cell after an edit', () => {
  const [, sheet] = book('Data');
  sheet.dataValidations.add('A2', custom('A2>$B$2'));
  sheet.getCell('C6').dataValidation = sheet.getCell('A2').dataValidation;
  sheet.insertRow(4, []);
  assert.deepEqual(rules(sheet), { A2: ['A2>$B$2'], C7: ['C7>$B$2'] });
  assert.deepEqual(sheet.model.dataValidations.C7.formulae, ['C7>$B$2']);
});

test('a rule for whole columns splits without a visit of its cells', () => {
  const [, sheet] = book('Data');
  format(sheet, 'A:C', expression('AND(A1=A2,SUM(A1:A5)>0)'));
  const start = process.cpuUsage().user;
  for (let i = 0; i < 20; i++) sheet.insertRow(100, []);
  assert.ok(process.cpuUsage().user - start < 1e6);
  assert.ok(sheet.conditionalFormattings.length < 30);
});
