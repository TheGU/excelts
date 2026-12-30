import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const path = 'xl/workbook.xml';
const east = { name: 'Rate', ranges: ['East!$A$1'] };
const west = {
  name: 'Rate',
  ranges: ["'O''Brien'!$A$1"],
  hidden: true,
  comment: 'Tax & fee _x0041_',
};
const globalRate = { name: 'Rate', ranges: ['East!$A$3'] };
const first =
  '<definedName name="Rate" localSheetId="0" hidden="1" comment="Tax &amp; fee _x005F_x0041_">\'O\'\'Brien\'!$A$1</definedName>';
const second = '<definedName name="Rate" localSheetId="1">East!$A$1</definedName>';

async function fixture(xml = first + second) {
  const book = new Workbook();
  for (const title of ["O'Brien", 'East']) {
    const sheet = book.addWorksheet(title);
    sheet.addRow([title === 'East' ? 4 : 3, { formula: 'Rate*2' }]);
    sheet.pageSetup.printArea = 'A1:B3';
  }
  const sheet = book.getWorksheet('East');
  sheet.getCell('A3').value = 5;
  sheet.getCell('A3').name = 'Rate';
  sheet.autoFilter = 'A1:B3';
  const files = unzipSync(await book.xlsx.writeBuffer());
  files[path] = strToU8(
    strFromU8(files[path]).replace('</definedNames>', () => xml + '</definedNames>'),
  );
  return zipSync(files);
}
const local = (sheet) => sheet.model.localDefinedNames;
const read = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());

test('same name can be scoped independently to workbook and two worksheets', async () => {
  const source = await new Workbook().xlsx.load(
    await fixture(
      first +
        second +
        '<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">East!$A$1:$B$3</definedName>',
    ),
  );
  const copy = new Workbook();
  copy.model = source.model;
  for (const book of [source, copy, await read(copy)]) {
    const a = book.getWorksheet("O'Brien");
    const b = book.getWorksheet('East');
    assert.deepEqual(local(a), [west]);
    assert.deepEqual(local(b), [east]);
    assert.deepEqual(book.definedNames.model, [globalRate]);
    assert.deepEqual(a.getCell('A1').names, []);
    assert.deepEqual(b.getCell('A3').names, ['Rate']);
    assert.equal(a.getCell('B1').formula, 'Rate*2');
    assert.equal(b.pageSetup.printArea, 'A1:B3');
    assert.equal(b.autoFilter, 'A1:B3');
  }
});

test('local ranges follow tab order, quoting, global moves and sheet removal', async () => {
  const book = await new Workbook().xlsx.load(await fixture());
  const a = book.getWorksheet("O'Brien");
  const b = book.getWorksheet('East');
  a.name = "One, O'Brien";
  a.orderNo = 1;
  b.orderNo = 0;
  b.spliceRows(1, 0, [123]);
  b.spliceColumns(1, 0, [42]);
  assert.deepEqual(local(b), [{ name: 'Rate', ranges: ['East!$B$2'] }]);
  assert.deepEqual(book.definedNames.model, [{ name: 'Rate', ranges: ['East!$B$4'] }]);
  const copy = await read(book);
  assert.deepEqual(
    copy.worksheets.map((s) => s.name),
    ['East', "One, O'Brien"],
  );
  assert.deepEqual(local(copy.worksheets[0]), local(b));
  assert.deepEqual(local(copy.worksheets[1]), [{ ...west, ranges: ["'One, O''Brien'!$A$1"] }]);
  b.spliceRows(2, 1);
  assert.equal(local(b), undefined);
  book.removeWorksheet(a.id);
  const replacement = book.addWorksheet('New');
  assert.equal(replacement.id, a.id);
  assert.equal(local(replacement), undefined);
  for (const sheet of (await read(book)).worksheets) assert.equal(local(sheet), undefined);
});

test('local rectangles and unions use detached worksheet models and sparse range edits', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const model = sheet.model;
  model.localDefinedNames = [
    { name: 'Inputs', ranges: ['Data!$B$2:$D$4', 'Data!$F$2'], hidden: false },
  ];
  sheet.model = model;
  model.localDefinedNames[0].ranges.length = 0;
  const snap = local(sheet);
  assert.deepEqual(snap[0].ranges, ['Data!$B$2:$D$4', 'Data!$F$2']);
  snap[0].name = 'Changed';
  sheet.spliceRows(3, 0, []);
  assert.deepEqual(local(sheet), [
    { name: 'Inputs', ranges: ['Data!$B$2:$D$2', 'Data!$F$2', 'Data!$B$4:$D$5'], hidden: false },
  ]);
  assert.deepEqual(local((await read(book)).getWorksheet()), local(sheet));
  const cleared = sheet.model;
  delete cleared.localDefinedNames;
  sheet.model = cleared;
  assert.equal(local(sheet), undefined);
});

test('local and workbook ranges preflight the whole splice before either moves', () => {
  for (const edge of ['local', 'global']) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Data');
    sheet.getCell('A1').value = 'Still';
    sheet.model = {
      ...sheet.model,
      localDefinedNames: [
        { name: 'Local', ranges: [edge === 'local' ? 'Data!$XFD$1' : 'Data!$A$1'] },
      ],
    };
    book.definedNames.add(edge === 'global' ? 'Data!XFD1' : 'Data!A1', 'Global');
    const before = book.model;
    assert.throws(() => sheet.spliceColumns(1, 0, [1]), RangeError);
    assert.deepEqual(book.model, before);
  }
});

test('unusable local names are skipped and resource limits leave the workbook detached from failed loads', async () => {
  for (const xml of [
    second.replace('East!', 'Other!'),
    second.replace('East!$A$1', 'SUM(East!A1))'),
    second.replace('East!$A$1', '42+'),
    second.replace('East!$A$1', 'East!$XFE$1'),
    second.replace('Id="1"', 'Id="-1"'),
    second.replace('Id="1"', 'Id="2"'),
    second.replace('Rate', '_xlnm.Unknown'),
  ]) {
    const copy = await new Workbook().xlsx.load(await fixture(first + xml));
    assert.deepEqual(local(copy.getWorksheet("O'Brien")), [west], xml);
    assert.equal(local(copy.getWorksheet('East')), undefined, xml);
    assert.deepEqual(copy.definedNames.model, [globalRate]);
    assert.equal(copy.getWorksheet('East').pageSetup.printArea, 'A1:B3');
  }
  const book = new Workbook();
  const old = book.addWorksheet('Old');
  const bytes = await fixture(second.replace('East!$A$1', 'East!A1,East!B2'));
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxDefinedRanges: 4 } }), {
    code: 'LIMIT',
    limit: 'maxDefinedRanges',
  });
  assert.equal(book.getWorksheet(), old);
});

test('invalid model data cannot replace a local scope', async () => {
  const book = await new Workbook().xlsx.load(await fixture());
  const sheet = book.getWorksheet('East');
  for (const records of [
    [east, east],
    [{ ...east, ranges: [] }],
    [{ ...east, ranges: ['Missing!A1'] }],
    [{ ...east, name: '_xlnm.Print_Area' }],
    [{ ...east, hidden: 1 }],
    [{ ...east, comment: 1 }],
  ]) {
    assert.throws(() => {
      sheet.model = { ...sheet.model, localDefinedNames: records };
    });
    assert.deepEqual(local(sheet), [east]);
  }
});

test('scope owner and targets stay independent through staged loads, movement and replacement', async () => {
  const book = new Workbook();
  const report = book.addWorksheet('Report');
  const inputs = book.addWorksheet('Inputs');
  inputs.getCell('A1').value = 5;
  report.getCell('B1').value = { formula: 'Rate*2' };
  const records = [
    { name: 'Rate', ranges: ['Inputs!$A$1'] },
    { name: 'Areas', ranges: ['Report!$B$1', 'Inputs!$D$1:$D$3'], comment: 'Both' },
  ];
  report.model = { ...report.model, localDefinedNames: records };
  const copy = new Workbook();
  const old = copy.addWorksheet('Inputs');
  copy.model = book.model;
  old.name = 'Detached';
  for (const candidate of [copy, await read(book)]) {
    const owner = candidate.getWorksheet('Report');
    const target = candidate.getWorksheet('Inputs');
    assert.deepEqual(local(owner), records);
    assert.equal(local(target), undefined);
    assert.deepEqual(target.getCell('A1').names, []);
    owner.name = 'Totals';
    target.name = "O'Brien";
    target.orderNo = -1;
    target.spliceRows(1, 0, [0]);
    target.spliceColumns(1, 0, [0]);
    assert.deepEqual(local(owner), [
      { name: 'Rate', ranges: ["'O''Brien'!$B$2"] },
      { name: 'Areas', ranges: ['Totals!$B$1', "'O''Brien'!$E$2:$E$4"], comment: 'Both' },
    ]);
    const reloaded = await read(candidate);
    assert.deepEqual(local(reloaded.worksheets[1]), local(owner));
    assert.equal(reloaded.worksheets[1].getCell('B1').formula, 'Rate*2');
    candidate.removeWorksheet(target.id);
    assert.equal(candidate.addWorksheet("O'Brien").id, target.id);
    assert.deepEqual(local(owner), [{ name: 'Areas', ranges: ['Totals!$B$1'], comment: 'Both' }]);
    assert.deepEqual(local((await read(candidate)).getWorksheet('Totals')), local(owner));
  }
});

test('a failing splice in a peer scope leaves every name and the target untouched', () => {
  const book = new Workbook();
  const target = book.addWorksheet('Inputs');
  target.getCell('B1').value = 5;
  target.getCell('B1').name = 'Rate';
  for (const name of ['Inputs', 'First', 'Second']) {
    const owner = book.getWorksheet(name) ?? book.addWorksheet(name);
    owner.model = {
      ...owner.model,
      localDefinedNames: [
        { name: 'Rate', ranges: [name === 'Second' ? 'Inputs!$XFD$1' : 'Inputs!$B$1'] },
      ],
    };
  }
  const before = book.model;
  assert.throws(() => target.spliceColumns(1, 0, [1]), RangeError);
  assert.deepEqual(book.model, before);
  book.removeWorksheet('Second');
  target.spliceColumns(1, 0, [1]);
  assert.deepEqual(local(book.getWorksheet('First')), [{ name: 'Rate', ranges: ['Inputs!$C$1'] }]);
  assert.deepEqual(local(target), local(book.getWorksheet('First')));
  assert.deepEqual(target.getCell('C1').names, ['Rate']);
});

test('all tab permutations use zero-based scope positions even with sparse IDs and deleted targets', async () => {
  const base = new Workbook();
  const titles = ['One', 'Two', 'Three'];
  for (const title of titles) base.addWorksheet(title);
  const snapshot = base.model;
  for (const [index, sheet] of snapshot.worksheets.entries()) {
    sheet.id = [120, 7, 700][index];
    sheet.localDefinedNames = [{ name: 'Same', ranges: [titles[(index + 1) % 3] + '!$B$3'] }];
  }
  for (const first of [0, 1, 2]) {
    for (const second of [0, 1, 2]) {
      if (first === second) continue;
      const order = [first, second, 3 - first - second];
      for (const removed of [-1, 0, 1, 2]) {
        const book = new Workbook();
        book.model = snapshot;
        const all = book.worksheets;
        order.forEach((index, position) => (all[index].orderNo = position));
        if (removed !== -1) book.removeWorksheet(all[removed].id);
        for (const sheet of book.worksheets) sheet.spliceRows(1, 0, [], []);
        const expected = order.filter((i) => i !== removed && (i + 1) % 3 !== removed);
        const bytes = await book.xlsx.writeBuffer();
        const xml = strFromU8(unzipSync(bytes)[path]);
        assert.deepEqual(
          [...xml.matchAll(/localSheetId="(\d+)"/g)].map((match) => Number(match[1])),
          expected.map((i) => book.worksheets.indexOf(all[i])),
        );
        const copy = await new Workbook().xlsx.load(bytes);
        for (const i of expected)
          assert.deepEqual(local(copy.getWorksheet(titles[i])), [
            { name: 'Same', ranges: [titles[(i + 1) % 3] + '!$B$5'] },
          ]);
        assert.deepEqual(copy.definedNames.model, []);
      }
    }
  }
});

test('local formula records retain arithmetic and calls outside the range registry', async () => {
  for (const formula of ['SUM(East!A1)', '42+1']) {
    const bytes = await fixture(second.replace('East!$A$1', formula));
    const book = await new Workbook().xlsx.load(bytes);
    const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.deepEqual(copy.getWorksheet('East').model.definedNameFormulas, [
      { name: 'Rate', formula },
    ]);
    assert.equal(copy.getWorksheet('East').model.localDefinedNames, undefined);
  }
});
