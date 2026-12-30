import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

function xml(index = '0') {
  return (
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
    '<row r="1"><c r="A1" t="s"><v>' +
    index +
    '</v></c><c r="B1" t="s"><v>1</v></c></row>' +
    '<row r="3"><c r="A3" t="s"><v>' +
    index +
    '</v></c></row></sheetData></worksheet>'
  );
}
function direct(workbook, settings = {}, key = 'iterator', source = Readable.from([xml()])) {
  return new stream.xlsx.WorksheetReader({
    workbook,
    id: 1,
    [key]: source,
    options: { worksheets: 'emit', ...settings },
  });
}
async function values(reader) {
  const result = [];
  for await (const row of reader) result.push(row.values.slice(1));
  return result;
}
const modes = [
  {},
  { sharedStrings: 'cache' },
  { sharedStrings: 'emit' },
  { sharedStrings: 'ignore' },
];
test('a direct worksheet without an owner cache keeps shared string references', async () => {
  for (const key of ['iterator', 'entry']) {
    for (const mode of modes) {
      const reader = direct(new Workbook(), mode, key);
      assert.deepEqual(await values(reader), [
        [{ sharedString: 0 }, { sharedString: 1 }],
        [{ sharedString: 0 }],
      ]);
    }
  }
});

test('a direct worksheet resolves its owner cache independently of sheet options', async () => {
  const source = new Workbook();
  source
    .addWorksheet()
    .addRow(['東京', { richText: [{ text: 'Total ', font: { bold: true } }, { text: '€' }] }]);
  const owner = new stream.xlsx.WorkbookReader(Readable.from([await source.xlsx.writeBuffer()]));
  await owner.read();
  assert.equal(owner.sharedStrings[0], '東京');
  assert.equal(owner.sharedStrings[1].richText[0].font.bold, true);
  for (const key of ['iterator', 'entry']) {
    for (const mode of modes) {
      const result = await values(direct(owner, mode, key));
      assert.equal(result[0][0], '東京');
      assert.equal(result[0][1].richText[0].font.bold, true);
      assert.equal(result[0][1].richText[1].text, '€');
      assert.deepEqual(result[1], ['東京']);
    }
  }
});

test('direct string tables are selected once when the reader starts', async () => {
  const owner = new Workbook();
  let accesses = 0;
  let selected = ['old', 'old'];
  Object.defineProperty(owner, 'sharedStrings', {
    get() {
      accesses++;
      return selected;
    },
  });
  const reader = direct(
    owner,
    {},
    'iterator',
    (async function* () {
      selected = ['later', 'later'];
      yield xml();
    })(),
  );
  selected = ['', 'second'];
  assert.equal(accesses, 0);
  assert.deepEqual(await values(reader), [['', 'second'], ['']]);
  assert.equal(accesses, 1);
  await direct(owner, { worksheets: 'ignore', hyperlinks: 'cache' }).read();
  assert.equal(accesses, 1);
});

test('malformed shared string indices and invalid cache entries stay errors', async () => {
  for (const index of ['-1', '1.5', '2e0', '9007199254740992']) {
    for (const owner of [
      new Workbook(),
      Object.assign(new Workbook(), { sharedStrings: ['one', 'two'] }),
    ]) {
      await assert.rejects(direct(owner, {}, 'entry', Readable.from([xml(index)])).read(), {
        code: 'DATA',
      });
    }
  }
  for (const table of [[], [, 'two'], [null, 'two'], [42, 'two'], [{ formula: '1+1' }, 'two']]) {
    const owner = Object.assign(new Workbook(), { sharedStrings: table });
    await assert.rejects(direct(owner, { sharedStrings: 'ignore' }).read(), { code: 'DATA' });
  }
});

test('direct string table lookups only access requested entries once per cell', async () => {
  const owner = new Workbook();
  const table = ['unused', 'second'];
  let gets = 0;
  Object.defineProperty(table, 0, {
    get() {
      gets++;
      return 'first';
    },
  });
  Object.defineProperty(table, 9999, {
    get() {
      throw new Error('unused');
    },
  });
  Object.assign(owner, { sharedStrings: table });
  assert.deepEqual(await values(direct(owner)), [['first', 'second'], ['first']]);
  assert.equal(gets, 2);
});
