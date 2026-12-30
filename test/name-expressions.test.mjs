import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { ModelContainer, Workbook, stream } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const path = 'xl/workbook.xml';
const revenue = { name: 'Revenue', formula: 'Report!$A$1*3', comment: 'Net & fees', hidden: false };
const globalNames = [
  revenue,
  { name: 'Growth', formula: '1+2' },
  { name: 'Summary', formula: 'SUM(Report!$A$1:$A$3)' },
];
const localNames = [
  { name: 'Revenue', formula: 'IF(Report!$A$1=2,"a,b","c")', hidden: true },
  { name: 'Window', formula: 'OFFSET(Report!$A$1,0,0,3,1)' },
];
const save = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());

async function fixture(markup) {
  const book = new Workbook();
  book.addWorksheet('Report').addRow([2, { formula: 'Revenue', result: 6 }]);
  book.addWorksheet("O'Brien, Ltd");
  const parts = unzipSync(await book.xlsx.writeBuffer());
  parts[path] = strToU8(
    strFromU8(parts[path]).replace(
      '</sheets>',
      () => `</sheets><definedNames>${markup}</definedNames>`,
    ),
  );
  return zipSync(parts);
}
function fragment(body, attrs = '') {
  return `<definedName name="Revenue"${attrs}>${body}</definedName>`;
}
const scope = ' localSheetId="1"';
const example =
  fragment('Report!$A$1*3', ' hidden="0" comment="Net &amp; fees"') +
  fragment('IF(Report!$A$1=2,"a,b","c")', scope + ' hidden="1"');

test('formula names keep separate scopes, attributes and cached dependents through edits and models', async () => {
  const book = await new Workbook().xlsx.load(await fixture(example));
  assert.deepEqual(book.model.definedNameFormulas, [revenue]);
  const sheet = book.getWorksheet(2);
  assert.deepEqual(sheet.model.definedNameFormulas, [localNames[0]]);
  assert.equal(book.getWorksheet(1).getCell('B1').result, 6);
  assert.deepEqual(book.definedNames.model, []);
  assert.deepEqual(book.getWorksheet(1).getCell('A1').names, []);
  const snapshot = book.model;
  snapshot.definedNameFormulas[0].formula = '5+6';
  assert.deepEqual(book.model.definedNameFormulas, [revenue]);
  book.getWorksheet(1).orderNo = 1;
  sheet.orderNo = 0;
  const restored = new Workbook();
  restored.model = book.model;
  const copy = await save(restored);
  assert.deepEqual(copy.model.definedNameFormulas, [revenue]);
  assert.deepEqual(copy.worksheets[0].model.definedNameFormulas, [localNames[0]]);
  assert.equal(copy.getWorksheet('Report').getCell('B1').formula, 'Revenue');
  assert.equal(copy.getWorksheet('Report').getCell('B1').result, 6);
  copy.removeWorksheet(copy.worksheets[0].id);
  assert.equal((await save(copy)).worksheets[0].model.definedNameFormulas, undefined);
});

test('formula syntax stays distinct from scalars, quoted references and unions', async () => {
  const book = await new Workbook().xlsx.load(await fixture(''));
  const names = [
    ...globalNames,
    ...[
      '"a" & "b"',
      'IF(1<2,"a,b","a""b")',
      "SUM('O''Brien, Ltd'!A1:B2,MAX(2,3))",
      '1.5E-2*100%',
      '(1+2)^2',
      'IF(Revenue<>0,-Revenue,0)',
      'TODAY()',
      'SUM(Report!A1)',
      '42+1',
      'SUM(Report!$A:$XFD)',
      'COUNT(1:$1048576)',
      'IF(A1=1,"[Other.xlsx]","[OK]")',
    ].map((formula, i) => ({ name: 'Example_' + i, formula })),
  ];
  const constants = [
    { name: 'Label', value: '1+2' },
    { name: 'Negative', value: -1 },
  ];
  const ranges = [{ name: 'Both', ranges: ['Report!$A$1', "'O''Brien, Ltd'!$B$1"] }];
  book.model = {
    ...book.model,
    definedNames: ranges,
    definedNameConstants: constants,
    definedNameFormulas: names,
  };
  const copy = await save(book);
  assert.deepEqual(copy.model.definedNameFormulas, names);
  assert.deepEqual(copy.model.definedNameConstants, constants);
  assert.deepEqual(copy.definedNames.model, ranges);
  copy.definedNames.model = [];
  assert.deepEqual((await save(copy)).model.definedNameFormulas, names);
});

test('standalone workbook parser keeps nested arguments, escaped quotes and raw names intact', async () => {
  const xml = unzipSync(
    await fixture(
      example +
        '<definedName name="Series">OFFSET(Report!$A$1,0,0,3,1)</definedName><definedName name="Ranges">Report!A1,\'O\'\'Brien, Ltd\'!B1</definedName>',
    ),
  )[path];
  const parsed = await new Workbook().xlsx.parseWorkbook(Readable.from([xml]), {
    limits: { maxDefinedRanges: 5 },
  });
  assert.deepEqual(
    parsed.definedNames.map((x) => x.ranges),
    [
      [revenue.formula],
      [localNames[0].formula],
      [localNames[1].formula],
      ['Report!A1', "'O''Brien, Ltd'!B1"],
    ],
  );
});

test('same-scope name collisions fail atomically across models, range and matrix APIs', async () => {
  const book = await new Workbook().xlsx.load(await fixture(example));
  const sheet = book.getWorksheet(2);
  const before = book.model;
  for (const change of [
    () => {
      book.definedNames.model = [{ name: 'Revenue', ranges: ['Report!A1'] }];
    },
    () => book.definedNames.add('Report!A1', 'Revenue'),
    () => book.definedNames.getMatrix('Revenue').addCell('Report!A1'),
    () => {
      book.model = { ...book.model, definedNameConstants: [{ name: 'Revenue', value: 3 }] };
    },
    () => {
      sheet.model = {
        ...sheet.model,
        localDefinedNames: [{ name: 'Revenue', ranges: ['Report!A1'] }],
      };
    },
    () => {
      sheet.model = { ...sheet.model, definedNameConstants: [{ name: 'Revenue', value: 0 }] };
    },
  ]) {
    assert.throws(change, RangeError);
    assert.deepEqual(book.model, before);
  }
});

const invalid = [
  '1+',
  '1*',
  '(1+2',
  'SUM(A1))',
  'IF(1,2,)',
  'SUM([Other.xlsx]Data!A1)',
  "SUM('[Other.xlsx]Data'!A1)",
  'SUM(Report!$XFE$1)',
  'SUM(Report!A1:)',
  'SUM(Report!$A:$XFE)',
  'COUNT(1:1048577)',
  '1+2,3',
  '"a" "b"',
  '1+'.repeat(4096) + '1',
];
test('bad formula models cannot replace either scope or masquerade as constants or ranges', async () => {
  const book = await new Workbook().xlsx.load(await fixture(example));
  const before = book.model;
  for (const bad of [
    null,
    {},
    [revenue, revenue],
    [{ ...revenue, hidden: 1 }],
    [{ ...revenue, value: 1 }],
    [{ ...revenue, ranges: [] }],
    [{ ...revenue, name: '_xlnm.Bad' }],
    ...[...invalid, '=1+2', 'Report!A1', '1', '-1', 'TRUE', '"literal"', undefined, 123].map(
      (formula) => [{ ...revenue, formula }],
    ),
  ]) {
    assert.throws(() => {
      book.model = { ...book.model, definedNameFormulas: bad };
    });
    const sheet = book.getWorksheet(2);
    assert.throws(() => {
      sheet.model = { ...sheet.model, definedNameFormulas: bad };
    });
    assert.deepEqual(book.model, before);
  }
});

test('invalid expressions are skipped and over-budget loads leave the original workbook intact', async () => {
  const valid = fragment('1+2');
  // The first of two records for one name wins.
  for (const other of [valid, fragment('1'), fragment('Report!A1')]) {
    const { model } = await new Workbook().xlsx.load(await fixture(valid + other));
    assert.deepEqual(model.definedNameFormulas, [{ name: 'Revenue', formula: '1+2' }]);
    assert.equal(model.definedNameConstants, undefined);
    assert.deepEqual(model.definedNames, []);
  }
  for (const body of invalid) {
    const copy = await new Workbook().xlsx.load(await fixture(fragment(body)));
    assert.equal(copy.model.definedNameFormulas, undefined, body);
    assert.deepEqual(copy.getWorksheet().getCell('B1').value, { formula: 'Revenue', result: 6 });
  }
  const book = new Workbook();
  const previous = book.addWorksheet('Original');
  const bytes = await fixture(example);
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxDefinedRanges: 1 } }), {
    code: 'LIMIT',
    limit: 'maxDefinedRanges',
  });
  assert.equal(book.getWorksheet(), previous);
  await book.xlsx.load(bytes, { limits: { maxDefinedRanges: 2 } });
  assert.deepEqual(book.model.definedNameFormulas, [revenue]);
});

test('streaming writer and ModelContainer retain named expressions in both scopes', async () => {
  const book = new stream.xlsx.WorkbookWriter();
  book.model = { ...book.model, definedNameFormulas: globalNames };
  const sheet = book.addWorksheet('Report');
  sheet.model = { ...sheet.model, definedNameFormulas: localNames };
  sheet.addRow([2, { formula: 'Summary', result: 2 }]).commit();
  await book.commit();
  const container = await new ModelContainer().xlsx.load(book.stream.read());
  assert.deepEqual(container.model.definedNameFormulas, globalNames);
  const copy = await save(container);
  assert.deepEqual(copy.model.definedNameFormulas, globalNames);
  assert.deepEqual(copy.getWorksheet().model.definedNameFormulas, localNames);
  assert.equal(copy.getWorksheet().getCell('B1').result, 2);
});

test('named formula scanning handles deep groups and the exact length boundary iteratively', async () => {
  const book = new Workbook();
  book.addWorksheet('Report');
  const formula = '('.repeat(4095) + '42' + ')'.repeat(4095);
  book.model = { ...book.model, definedNameFormulas: [{ name: 'Deep', formula }] };
  assert.equal((await save(book)).model.definedNameFormulas[0].formula, formula);
  assert.throws(() => {
    book.model = { ...book.model, definedNameFormulas: [{ name: 'Deep', formula: formula + ' ' }] };
  }, RangeError);
  assert.throws(() => {
    book.model = {
      ...book.model,
      definedNameConstants: [{ name: 'Bad', value: 1, formula: '1+2' }],
    };
  }, TypeError);
});
