import test from 'node:test';
import { Readable } from 'node:stream';
import assert from 'node:assert/strict';
import { ModelContainer, Workbook, stream } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const path = 'xl/workbook.xml';
const globals = [
  { name: 'Amount', value: -125, comment: 'Tax & fee' },
  { name: 'Enabled', value: true },
  { name: 'Empty', value: '', hidden: false },
];
const locals = [
  { name: 'Amount', value: 42 },
  { name: 'Caption', value: 'Jan, "sales"! O\'Brien & _x0041_', hidden: true },
  { name: 'Enabled', value: false },
];
const fragment = (body, attrs = '') =>
  '<definedName name="Amount"' + attrs + '>' + body + '</definedName>';
const scope = ' localSheetId="0"';
const markup =
  fragment('-1.25E+2', ' comment="Tax &amp; fee"') +
  '<definedName name="Enabled">TRUE</definedName><definedName name="Empty" hidden="0">""</definedName>' +
  fragment('42', scope) +
  '<definedName name="Caption" localSheetId="0" hidden="1">"Jan, ""sales""! O&apos;Brien &amp; _x005F_x0041_"</definedName>' +
  '<definedName name="Enabled" localSheetId="0">FALSE</definedName>';
async function fixture(definitions = markup) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  sheet.addRow([{ formula: 'Amount*2' }, { formula: 'Caption' }, { formula: 'Enabled' }]);
  book.addWorksheet('Other');
  const files = unzipSync(await book.xlsx.writeBuffer());
  files[path] = strToU8(
    strFromU8(files[path]).replace(
      '</sheets>',
      () => '</sheets><definedNames>' + definitions + '</definedNames>',
    ),
  );
  return zipSync(files);
}
const load = async (xml, options) => new Workbook().xlsx.load(await fixture(xml), options);
const copy = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());

test('constant values, names and attributes round trip independently in both scopes', async () => {
  const book = await load();
  const restored = new Workbook();
  restored.model = book.model;
  for (const current of [book, restored, await copy(restored)]) {
    assert.deepEqual(current.model.definedNameConstants, globals);
    const sheet = current.getWorksheet('Report');
    assert.deepEqual(sheet.model.definedNameConstants, locals);
    assert.equal(current.getWorksheet('Other').model.definedNameConstants, undefined);
    assert.deepEqual(current.definedNames.model, []);
    assert.deepEqual(sheet.getCell('A1').names, []);
    assert.deepEqual(
      ['A1', 'B1', 'C1'].map((a) => sheet.getCell(a).formula),
      ['Amount*2', 'Caption', 'Enabled'],
    );
  }
});

test('typed literal values never become executable formulas or ranges on export', async () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const values = [
    0,
    -0,
    0.5,
    1e-18,
    3e23,
    false,
    true,
    'TRUE',
    '42',
    '=1+2',
    'Data!$A$1',
    '"',
    'a\rb\n<&>\t',
    '_x0041_',
    '""!"',
  ];
  const names = values.map((value, i) => ({ name: 'Data_' + i, value }));
  book.model = { ...book.model, definedNameConstants: names };
  names[0].value = 'Changed';
  book.model.definedNameConstants[0].value = 'Changed again';
  assert.deepEqual(
    (await copy(book)).model.definedNameConstants.map((entry) => entry.value),
    values,
  );
});

test('local constants follow the owner, survive edits, and disappear on removal or replacement', async () => {
  const book = await load();
  const sheet = book.getWorksheet('Report');
  sheet.name = 'Renamed';
  sheet.orderNo = 3;
  sheet.spliceRows(1, 0, []);
  sheet.getCell('A3').name = 'RangeName';
  const model = sheet.model;
  model.definedNameConstants[0].value = 0;
  assert.deepEqual(sheet.model.definedNameConstants, locals);
  sheet.model = model;
  model.definedNameConstants.length = 0;
  const reloaded = await copy(book);
  assert.equal(reloaded.worksheets[0].model.definedNameConstants, undefined);
  assert.equal(reloaded.worksheets[1].model.definedNameConstants[0].value, 0);
  const clear = sheet.model;
  delete clear.definedNameConstants;
  sheet.model = clear;
  assert.equal(sheet.model.definedNameConstants, undefined);
  reloaded.removeWorksheet(sheet.id);
  const replacement = reloaded.addWorksheet('Renamed');
  assert.equal(replacement.id, sheet.id);
  assert.equal(replacement.model.definedNameConstants, undefined);
  assert.deepEqual((await copy(reloaded)).model.definedNameConstants, globals);
});

test('range mutations preflight constant collisions without losing prior names', async () => {
  const book = await load();
  const cell = book.getWorksheet().getCell('A1');
  cell.name = 'Original';
  const before = book.model;
  for (const mutate of [
    () => book.definedNames.add('Report!B1', 'Amount'),
    () => book.definedNames.getMatrix('Amount'),
    () => {
      cell.names = ['OtherName', 'Amount'];
    },
    () => {
      book.definedNames.model = [{ name: 'Amount', ranges: ['Other!A1'] }];
    },
    () => {
      book.model = { ...book.model, definedNameConstants: [{ name: 'Original', value: true }] };
    },
    () => {
      const sheet = book.getWorksheet();
      sheet.model = {
        ...sheet.model,
        localDefinedNames: [{ name: 'Enabled', ranges: ['Report!A1'] }],
      };
    },
  ]) {
    assert.throws(mutate, RangeError);
    assert.deepEqual(book.model, before);
  }
  book.definedNames.model = [{ name: 'Caption', ranges: ['Report!A2'] }];
  assert.deepEqual((await copy(book)).model.definedNameConstants, globals);
  assert.deepEqual(book.getWorksheet().getCell('A2').names, ['Caption']);
});

test('invalid model constants are rejected before either scope is replaced', async () => {
  const book = await load();
  const before = book.model;
  const valid = globals[0];
  for (const bad of [
    null,
    {},
    [valid, valid],
    [{ ...valid, name: '_xlnm.Bad' }],
    [{ ...valid, hidden: 1 }],
    [{ ...valid, comment: false }],
    ...[null, {}, undefined, NaN, Infinity, 'x'.repeat(32768), '\ud800'].map((value) => [
      { ...valid, value },
    ]),
  ]) {
    assert.throws(() => {
      book.model = { ...book.model, definedNameConstants: bad };
    });
    const sheet = book.getWorksheet();
    assert.throws(() => {
      sheet.model = { ...sheet.model, definedNameConstants: bad };
    });
    assert.deepEqual(book.model, before);
  }
});

test('invalid literals and repeated names are skipped and limits leave the old workbook intact', async () => {
  for (const attrs of ['', scope]) {
    const names = async (xml) => {
      const book = await load(xml);
      assert.equal(book.worksheets.length, 2);
      const { definedNames, localDefinedNames, definedNameConstants, definedNameFormulas } = attrs
        ? book.getWorksheet().model
        : book.model;
      assert.equal(definedNameFormulas, undefined);
      return [...(localDefinedNames ?? definedNames ?? []), ...(definedNameConstants ?? [])];
    };
    const constant = [{ name: 'Amount', value: 42 }];
    const number = fragment('42', attrs);
    const range = fragment('Report!A1', attrs);
    // The first of two records for one name wins.
    assert.deepEqual(await names(number + number), constant);
    assert.deepEqual(await names(number + range), constant);
    assert.deepEqual(await names(range + number), [{ name: 'Amount', ranges: ['Report!$A$1'] }]);
    for (const xml of [
      ...[
        '=1+1',
        '1+',
        '1e999',
        '1e-999',
        'NaN',
        '"unclosed',
        '"a" &amp;',
        '"one", "two"',
        '"a"b"',
        'SUM(Report!A1',
        '[Other.xlsx]Report!A1',
        '"' + 'x'.repeat(32768) + '"',
      ].map((text) => fragment(text, attrs)),
    ]) {
      assert.deepEqual(await names(xml), [], xml.slice(0, 100));
    }
  }
  const book = new Workbook();
  const old = book.addWorksheet('Old');
  await assert.rejects(book.xlsx.load(await fixture(), { limits: { maxDefinedRanges: 5 } }), {
    code: 'LIMIT',
    limit: 'maxDefinedRanges',
  });
  assert.equal(book.getWorksheet(), old);
  assert.deepEqual(
    (await load(undefined, { limits: { maxDefinedRanges: 6 } })).model.definedNameConstants,
    globals,
  );
});

test('standalone workbook parsing keeps quoted scalar text in one raw name record', async () => {
  const xml = unzipSync(await fixture())[path];
  const parsed = await new Workbook().xlsx.parseWorkbook(Readable.from([xml]));
  const caption = parsed.definedNames.find((record) => record.name === 'Caption');
  assert.deepEqual(caption, {
    name: 'Caption',
    hidden: true,
    localSheetId: 0,
    ranges: [`"Jan, ""sales""! O'Brien & _x0041_"`],
  });
});

test('a streamed sheet and model container preserve both scopes and cached formula values', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  writer.model = { ...writer.model, definedNameConstants: globals };
  const sheet = writer.addWorksheet('Report');
  sheet.model = { ...sheet.model, definedNameConstants: locals };
  sheet.addRow([{ formula: 'Amount*2', result: 84 }, { formula: 'Caption' }]).commit();
  await writer.commit();
  const container = await new ModelContainer().xlsx.load(writer.stream.read());
  assert.deepEqual(container.model.definedNameConstants, globals);
  assert.deepEqual(container.model.worksheets[0].definedNameConstants, locals);
  const reopened = await copy(container);
  assert.deepEqual(reopened.model.definedNameConstants, globals);
  assert.deepEqual(reopened.getWorksheet().model.definedNameConstants, locals);
  assert.equal(reopened.getWorksheet().getCell('A1').result, 84);
  assert.equal(reopened.getWorksheet().getCell('B1').formula, 'Caption');
});
