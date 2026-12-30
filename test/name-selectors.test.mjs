import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { Workbook, ModelContainer } from '@thegu/excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

function report() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  sheet.addTable({
    name: 'Sales',
    ref: 'A1',
    columns: [{ name: 'Team' }, { name: 'Net, USD' }, { name: 'Cost ] Q1' }],
    rows: [
      ['A', 2, 5],
      ['B', 4, 6],
    ],
  });
  sheet.getCell('D1').value = { formula: 'Revenue', result: 6 };
  return book;
}

const formulas = [
  'SUM(Sales[Net, USD])',
  'Sales[Net, USD]',
  'SUM(Sales[[#Data],[Net, USD]])',
  'SUM(Sales[[Team]:[Net, USD]])',
  'ROWS(Sales[#Data])',
  'Sales[[#All],[Team]:[Net, USD]]',
  'Sales[[#Headers],[#Data],[Team]]',
  'Sales[@[Net, USD]]',
  'Sales[@Team]',
  'XFE1[Team]',
  'Sales[[#Data], [#Totals], [Team] : [Net, USD]]',
  'Sales[[#This Row],[Net, USD]]',
  "SUM(Sales[Cost '] Q1],Report!A1)",
  "SUM(Sales[[#Headers],[O''Brien '[ Q1]])",
  "SUM(Sales[[Cost '] Q1]:[Cost '[ Q2]])",
  "IF(SUM(Sales['#header])>2,Sales['@name],0)",
  'SUM(Sales[Text (draft), "Net"],2)',
];
const names = formulas.map((formula, index) => ({
  name: index ? 'Item_' + index : 'Revenue',
  formula,
}));
const entry = 'xl/workbook.xml';
function patch(bytes, formula) {
  const parts = unzipSync(bytes);
  parts[entry] = strToU8(
    strFromU8(parts[entry]).replace(
      '</sheets>',
      () =>
        `</sheets><definedNames><definedName name="Test">${formula}</definedName></definedNames>`,
    ),
  );
  return zipSync(parts);
}
test('named table references preserve punctuation, calls and escaped headers through models', async () => {
  const book = report();
  const sheet = book.getWorksheet();
  const local = [{ ...names[1], name: 'Revenue', hidden: true, comment: 'Local' }];
  sheet.model = { ...sheet.model, definedNameFormulas: local };
  book.model = { ...book.model, definedNameFormulas: names };
  const loaded = await new ModelContainer().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(loaded.model.definedNameFormulas, names);
  assert.deepEqual(loaded.model.worksheets[0].definedNameFormulas, local);
  const copy = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  assert.deepEqual(copy.model.definedNameFormulas, names);
  assert.deepEqual(copy.getWorksheet().model.definedNameFormulas, local);
  assert.deepEqual(copy.definedNames.model, []);
  assert.equal(copy.getWorksheet().getTable('Sales').getColumn(1).name, 'Net, USD');
  assert.equal(copy.getWorksheet().getCell('D1').result, 6);
});

test('the standalone workbook reader separates range unions without breaking table selectors', async () => {
  const book = report();
  book.definedNames.model = [{ name: 'Union', ranges: ['Report!A1', 'Report!C3'] }];
  book.model = { ...book.model, definedNameFormulas: names };
  const xml = unzipSync(await book.xlsx.writeBuffer())[entry];
  const raw = await book.xlsx.parseWorkbook(Readable.from([xml]), {
    limits: { maxDefinedRanges: 2 + names.length },
  });
  assert.deepEqual(
    raw.definedNames.map((record) => record.ranges),
    [['Report!$A$1', 'Report!$C$3'], ...formulas.map((x) => [x])],
  );
  await assert.rejects(
    book.xlsx.parseWorkbook(Readable.from([xml]), {
      limits: { maxDefinedRanges: 1 + names.length },
    }),
    { code: 'LIMIT', limit: 'maxDefinedRanges' },
  );
});

test('unsupported selectors and external workbooks are skipped on import and rejected on assignment', async () => {
  const book = report();
  const bytes = await book.xlsx.writeBuffer();
  for (const formula of [
    'Sales[]',
    'Sales[ ]',
    'Sales[Team',
    'Sales[Team]]',
    'Sales[[Team]',
    'Sales[Team][Cost]',
    "Sales[Unclosed ']",
    'Sales[Team[Cost]]',
    'Sales[[#Data],]',
    'Sales[[#Data]Team]',
    'SUM(Sales[[#Data],[]])',
    'Sales[[[Team]]]',
    'Sales[[Team]:]',
    'Sales[#Invalid]',
    'Sales[[#Data],[#Data]]',
    'Sales[[#All],[#Headers],[Team]]',
    'Sales[[#This Row],[#Data]]',
    'Sales[[#Data]:[Team]]',
    'Sales[[Team],[Cost]]',
    'Sales[[Team]:[#Totals]]',
    'Sales[[Team]:[Cost]:[Team]]',
    'Sales[@[#Data]]',
    'R[Team]',
    'T'.repeat(256) + '[Team]',
    'A1[Team]',
    'R1C1[Team]',
    '[Book.xlsx]Sales[Team]',
    "SUM('[Other.xlsx]Sheet'!A1)",
    'SUM(Sales[Team],[1]Data!A1)',
    'Sales[Team]more',
    'SUM(Sales[Team])+',
    'Sales[' + 'A'.repeat(8192) + ']',
  ]) {
    assert.throws(
      () => {
        book.model = { ...book.model, definedNameFormulas: [{ name: 'X', formula }] };
      },
      RangeError,
      formula,
    );
    const copy = await new Workbook().xlsx.load(patch(bytes, formula));
    assert.equal(copy.model.definedNameFormulas, undefined, formula);
    assert.deepEqual(copy.definedNames.model, [], formula);
    assert.equal(copy.getWorksheet().getTable('Sales').getColumn(0).name, 'Team');
  }
});
