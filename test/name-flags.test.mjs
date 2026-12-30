import assert from 'node:assert/strict';
import test from 'node:test';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook } from '@thegu/excelts';

const rate = {
  name: 'Rate',
  ranges: ['Inputs!$A$1'],
  hidden: true,
  comment: 'Tax & fee\n"quoted" _x0041_',
};
const plain = { name: 'Rate', ranges: rate.ranges };
const xmlPath = 'xl/workbook.xml';
const copy = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());
function build() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Inputs');
  sheet.addRow([5, { formula: 'Rate*2' }]);
  book.definedNames.model = [structuredClone(rate)];
  return book;
}
async function input(xml) {
  const entries = unzipSync(await build().xlsx.writeBuffer());
  entries[xmlPath] = strToU8(
    strFromU8(entries[xmlPath]).replace(
      /<definedNames>.*?<\/definedNames>/s,
      () => '<definedNames>' + xml + '</definedNames>',
    ),
  );
  return zipSync(entries);
}

test('workbook range attributes survive detached snapshots, sheet edits and XML quoting', async () => {
  const book = build();
  const range = book.definedNames.getRanges('Rate');
  assert.deepEqual(range, rate);
  range.hidden = false;
  range.ranges.length = 0;
  const model = book.model;
  model.definedNames[0].comment = 'changed';
  assert.deepEqual(book.definedNames.model, [rate]);
  const restored = new Workbook();
  restored.model = book.model;
  const sheet = restored.getWorksheet();
  sheet.name = "O'Brien";
  sheet.spliceRows(1, 0, []);
  sheet.spliceColumns(1, 0, []);
  const expected = { ...rate, ranges: ["'O''Brien'!$B$2"] };
  assert.deepEqual(restored.definedNames.getRanges('Rate'), expected);
  const roundtrip = await copy(restored);
  assert.deepEqual(roundtrip.model.definedNames, [expected]);
  assert.deepEqual(roundtrip.getWorksheet().getCell('B2').names, ['Rate']);
  assert.equal(roundtrip.getWorksheet().getCell('C2').formula, 'Rate*2');
});

test('an edit preserves metadata until the last range disappears, including cell and grid replacements', async () => {
  const book = build();
  const names = book.definedNames;
  const sheet = book.getWorksheet();
  sheet.getCell('A1').names = ['Rate', 'Label'];
  assert.deepEqual(names.getRanges('Rate'), rate);
  const grid = names.getMatrix('Rate').findSheet('Inputs!A1');
  grid[1] = [undefined, undefined, { sheetName: 'Inputs', row: 1, col: 2, address: 'B1' }];
  assert.deepEqual(names.getRanges('Rate'), { ...rate, ranges: ['Inputs!$B$1'] });
  names.add('Inputs!B2:C2', 'Rate');
  names.remove('Inputs!B1', 'Rate');
  assert.deepEqual(names.getRanges('Rate'), { ...rate, ranges: ['Inputs!$B$2:$C$2'] });
  delete grid[2][2];
  assert.deepEqual((await copy(book)).definedNames.getRanges('Rate'), {
    ...rate,
    ranges: ['Inputs!$C$2'],
  });
  delete grid[2];
  names.add('Inputs!A1', 'Rate');
  assert.deepEqual(names.getRanges('Rate'), plain);
});

test('deletion and ID reuse clear obsolete metadata without changing surviving definitions', () => {
  for (const remove of [
    (book, s) => s.getCell('A1').removeAllNames(),
    (book, s) => s.spliceRows(1, 1),
    (book, s) => s.spliceColumns(1, 1),
    (book, s) => book.definedNames.spliceRows(s.name, 1, 1, 0),
    (book, s) => {
      book.removeWorksheet(s.id);
      book.addWorksheet(s.name);
    },
  ]) {
    const book = build();
    book.addWorksheet('Other');
    const names = book.definedNames;
    names.model = [rate, { ...rate, name: 'Survivor', ranges: ['Inputs!A1', 'Other!A1'] }];
    remove(book, book.getWorksheet('Inputs'));
    names.add('Inputs!A1', 'Rate');
    assert.deepEqual(names.getRanges('Rate'), plain);
    assert.deepEqual(names.getRanges('Survivor'), {
      ...rate,
      name: 'Survivor',
      ranges: ['Other!$A$1'],
    });
  }
});

test('repeated model keys replace flags and retained matrices keep their own definition', async () => {
  const book = build();
  const names = book.definedNames;
  const previous = names.getMatrix('Rate');
  const current = { ...rate, ranges: ['Inputs!$C$3'], hidden: false, comment: '' };
  names.model = [rate, current];
  assert.deepEqual(names.model, [current]);
  assert.deepEqual((await copy(book)).definedNames.model, [current]);
  previous.addCell('Inputs!A2');
  assert.deepEqual(names.getRanges('Old', previous), {
    ...rate,
    name: 'Old',
    ranges: ['Inputs!$A$1:$A$2'],
  });
  assert.deepEqual(names.model, [current]);
  names.model = [current, plain];
  assert.deepEqual(names.model, [plain]);
  names.model = [rate, { ...rate, ranges: [] }];
  names.add('Inputs!A1', 'Rate');
  assert.deepEqual(names.model, [plain]);
});

test('invalid visibility or comment rejects a replacement before exposing any changes', () => {
  const book = build();
  const names = book.definedNames;
  const old = names.getMatrix('Rate');
  for (const bad of [
    { hidden: 1 },
    { hidden: null },
    { comment: [] },
    { comment: '\ud800' },
    { comment: 'x'.repeat(32768) },
  ]) {
    assert.throws(() => {
      names.model = [plain, { ...rate, name: 'Bad', ...bad }];
    });
    assert.equal(names.getMatrix('Rate'), old);
    assert.deepEqual(names.model, [rate]);
  }
});

test('disjoint XML records can agree on attributes while conflicting or malformed ones are skipped', async () => {
  const record = (flags, ref = 'A1') =>
    '<definedName name="Rate" ' + flags + '>Inputs!' + ref + '</definedName>';
  const first = record('hidden="1" comment="Tax"');
  const book = await new Workbook().xlsx.load(
    await input(first + record('comment="Tax" hidden="true"', 'B1')),
  );
  assert.deepEqual(book.definedNames.model, [
    { ...rate, ranges: ['Inputs!$A$1:$B$1'], comment: 'Tax' },
  ]);
  const names = async (xml) =>
    (await new Workbook().xlsx.load(await input(xml))).definedNames.model;
  for (const other of [
    record('hidden="0" comment="Tax"', 'B1'),
    record('hidden="1" comment="Other"', 'B1'),
    first,
  ])
    assert.deepEqual(await names(first + other), [{ ...rate, comment: 'Tax' }]);
  assert.deepEqual(await names(record('hidden="maybe"')), [{ ...plain, hidden: false }]);
  assert.deepEqual(await names(record('function="1"')), [plain]);
  assert.deepEqual(await names(record('comment="' + 'x'.repeat(32768) + '"')), []);
});

test('the standalone part reader keeps flags and raw comments', async () => {
  const source = build();
  const xml = unzipSync(await source.xlsx.writeBuffer())[xmlPath];
  const parsed = await source.xlsx.parseWorkbook(Readable.from([xml]));
  assert.deepEqual(parsed.definedNames, [rate]);
  const comment = 'x'.repeat(32768);
  for (const [attr, fields] of [
    ['hidden="no"', { hidden: false }],
    ['comment="' + comment + '"', { comment }],
  ]) {
    const bytes = await input('<definedName name="Rate" ' + attr + '>Inputs!A1</definedName>');
    const raw = await source.xlsx.parseWorkbook(Readable.from([unzipSync(bytes)[xmlPath]]));
    assert.deepEqual(raw.definedNames, [{ name: 'Rate', ranges: ['Inputs!A1'], ...fields }]);
  }
});
