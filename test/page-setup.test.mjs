import assert from 'node:assert/strict';
import test from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, PaperSize, stream } from '@thegu/excelts';

test('page setup derives fit mode and validates numeric input on assignment and export', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Fit', { pageSetup: { fitToWidth: 1, fitToHeight: 0 } });
  assert.equal(sheet.pageSetup.fitToPage, true);
  assert.equal(sheet.pageSetup.margins.left, 0.7);
  assert.equal(
    book.addWorksheet('Scale', { pageSetup: { fitToWidth: 2, scale: 90 } }).pageSetup.fitToPage,
    false,
  );
  assert.throws(() => book.addWorksheet('Invalid', { pageSetup: { scale: 0 } }));
  assert.throws(() => sheet.getRow(1).addPageBreak(5, 3));
  sheet.pageSetup.margins.left = NaN;
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
});

test('model import accepts the XLSX none spelling retained by the ExcelJS reader', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Print');
  const model = book.model;
  const page = model.worksheets[0].pageSetup;
  page.cellComments = 'none';
  const target = new Workbook();
  target.model = model;
  sheet.model = model.worksheets[0];
  assert.equal(page.cellComments, 'none');
  assert.equal(sheet.pageSetup.cellComments, 'None');
  assert.equal(target.getWorksheet().pageSetup.cellComments, 'None');
  const loaded = await new Workbook().xlsx.load(await target.xlsx.writeBuffer());
  assert.equal(loaded.getWorksheet().pageSetup.cellComments, 'None');
  const held = target.getWorksheet();
  page.orientation = 'unknown';
  assert.throws(() => {
    target.model = model;
  }, /page setup/);
  assert.equal(target.getWorksheet(), held);
});

test('print areas and titles bind by tab position even with apostrophes, commas and reused IDs', async () => {
  const book = new Workbook();
  const first = book.addWorksheet('First');
  const report = book.addWorksheet("R&D, O'Brien", {
    pageSetup: {
      paperSize: PaperSize.A4,
      orientation: 'landscape',
      printArea: 'A1:D8&&F1:H8',
      printTitlesRow: '1:2',
      printTitlesColumn: 'A:C',
      fitToWidth: 1,
      fitToHeight: 0,
      showGridLines: true,
      horizontalCentered: true,
      firstPageNumber: 3,
    },
  });
  book.removeWorksheet(first.id);
  book.addWorksheet('Last').pageSetup.printArea = 'B2:D8';
  report.getRow(5).addPageBreak(2, 9);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const sheet = copy.getWorksheet(report.name);
  assert.deepEqual(sheet.pageSetup, { ...report.pageSetup, useFirstPageNumber: true });
  assert.equal(copy.getWorksheet('Last').pageSetup.printArea, 'B2:D8');
  assert.deepEqual(sheet.rowBreaks, [{ id: 5, min: 1, max: 8, man: 1 }]);
  assert.equal(sheet.findRow(5), undefined);
});

test('whole rows and columns in print areas become bounded rectangles without allocating cells', async () => {
  const book = new Workbook();
  const raw = '$b:$D&&2:$4&&G2:H3&&XFD:XFD&&1048576:1048576';
  const sheet = book.addWorksheet("O'Brien, Q1", { pageSetup: { printArea: raw } });
  sheet.getCell('C2').value = 7;
  const bytes = await book.xlsx.writeBuffer();
  assert.equal(sheet.pageSetup.printArea, raw);
  const names = strFromU8(unzipSync(bytes)['xl/workbook.xml']);
  assert.ok(names.includes("'O''Brien, Q1'!$B$1:$D$1048576"));
  assert.ok(names.includes("'O''Brien, Q1'!$A$2:$XFD$4"));
  const restored = await new Workbook().xlsx.load(bytes, {
    limits: { maxCells: 1, maxDefinedRanges: 5 },
  });
  const copy = restored.getWorksheet();
  assert.equal(
    copy.pageSetup.printArea,
    'B1:D1048576&&A2:XFD4&&G2:H3&&XFD1:XFD1048576&&A1048576:XFD1048576',
  );
  assert.equal(copy.actualRowCount, 1);
  assert.equal(copy.actualColumnCount, 1);
  assert.equal(copy.getCell('C2').value, 7);
  assert.equal(copy.findRow(1048576), undefined);
  await assert.rejects(restored.xlsx.load(bytes, { limits: { maxDefinedRanges: 4 } }), {
    code: 'LIMIT',
    limit: 'maxDefinedRanges',
  });
  assert.equal(restored.getWorksheet(), copy);
});

test('compact print names from other writers normalize on read and invalid coordinates are ignored', async () => {
  const book = new Workbook();
  book.addWorksheet('Print').pageSetup.printArea = 'A1:B2';
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/workbook.xml';
  const xml = strFromU8(parts[path]);
  const ref = "'Print'!$A$1:$B$2";
  assert.ok(xml.includes(ref));
  function printFile(area) {
    parts[path] = strToU8(xml.replace(ref, () => area));
    return zipSync(parts);
  }
  await book.xlsx.load(printFile("'Print'!$C:$E,'Print'!$1:$3"));
  assert.equal(book.getWorksheet().pageSetup.printArea, 'C1:E1048576&&A1:XFD3');
  for (const bad of ['C:A', '0:1', '1048577:1048577', 'XFE:XFE', 'C:2', 'A1:B']) {
    const copy = await new Workbook().xlsx.load(printFile("'Print'!" + bad));
    assert.equal(copy.getWorksheet().pageSetup.printArea, undefined, bad);
  }
});

test('print areas split over several names are combined in order', async () => {
  const book = new Workbook();
  book.addWorksheet('Print').pageSetup.printArea = 'A1:B2';
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/workbook.xml';
  const xml = strFromU8(parts[path]);
  const area = xml.match(/<definedName name="_xlnm\.Print_Area".*?<\/definedName>/)[0];
  const others = ['$D$4:$E$5', '#REF!', '$F$1:$F$9'].map((ref) =>
    area.replace('$A$1:$B$2', () => ref),
  );
  parts[path] = strToU8(xml.replace(area, () => area + others.join('')));
  const copy = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(copy.getWorksheet().pageSetup.printArea, 'A1:B2&&D4:E5&&F1:F9');
});

test('only bounded row, column and cell ranges are allowed for print names', async () => {
  for (const [key, value] of [
    ['printArea', 'XFE1:XFE2'],
    ['printArea', 'XFE:XFE'],
    ['printArea', '1048576:1048577'],
    ['printArea', 'Z:A'],
    ['printArea', '3:2'],
    ['printArea', 'A:1'],
    ['printArea', 'A1:Z2,other!A1'],
    ['printTitlesRow', '1:1048577'],
    ['printTitlesColumn', 'XFD:A'],
  ]) {
    const book = new Workbook();
    book.addWorksheet('Test').pageSetup[key] = value;
    await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  }
});

const pageMargins = () => ({ left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 });

test('worksheet options copy page settings shallowly and derive fit only on creation', async () => {
  const book = new Workbook();
  const input = { margins: pageMargins(), orientation: 'portrait', fitToWidth: 0 };
  const first = book.addWorksheet('Options', { pageSetup: input });
  const second = book.addWorksheet('Assigned');
  input.orientation = 'landscape';
  input.margins.left = 2;
  assert.equal(first.pageSetup.orientation, 'portrait');
  assert.equal(first.pageSetup.margins, input.margins);
  assert.equal(first.pageSetup.fitToPage, false);
  second.pageSetup = input;
  assert.equal(second.pageSetup, input);
  input.fitToWidth = 3;
  assert.equal(second.pageSetup.scale, undefined);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('Options').pageSetup.margins.left, 2);
  assert.equal(copy.getWorksheet('Assigned').pageSetup.fitToWidth, 3);
  assert.equal(copy.getWorksheet('Assigned').pageSetup.fitToPage, false);
});

test('sparse page models detach margins and validate edits on capture and restore', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const setup = { margins: pageMargins(), orientation: 'portrait' };
  sheet.pageSetup = setup;
  const model = book.model;
  assert.deepEqual(model.worksheets[0].pageSetup, setup);
  setup.margins.top = -1;
  assert.throws(() => book.model, RangeError);
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  const copy = new Workbook();
  copy.model = model;
  model.worksheets[0].pageSetup.margins.top = -1;
  assert.equal(copy.getWorksheet().pageSetup.margins.top, 1);
  assert.throws(() => {
    copy.model = model;
  }, RangeError);
  assert.equal(copy.getWorksheet().pageSetup.margins.top, 1);
});

test('document capture reads each supported page setting once and skips unrelated fields', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const reads = {};
  const read = (key, value) => {
    reads[key] = (reads[key] ?? 0) + 1;
    return value;
  };
  sheet.pageSetup = {
    get fitToPage() {
      return read('fitToPage', true);
    },
    get fitToWidth() {
      return read('fitToWidth', 2);
    },
    get margins() {
      return read('margins', pageMargins());
    },
    get printArea() {
      return read('printArea', 'A1:B2');
    },
    get ignored() {
      throw new Error('unrelated');
    },
  };
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(reads, { fitToPage: 1, fitToWidth: 1, margins: 1, printArea: 1 });
  assert.equal(copy.getWorksheet().pageSetup.fitToPage, true);
  assert.equal(copy.getWorksheet().pageSetup.printArea, 'A1:B2');
});

test('the documented A3 paper size has a named code and survives export', async () => {
  assert.equal(PaperSize.A3, 8);
  const book = new Workbook();
  book.addWorksheet('A3', { pageSetup: { paperSize: PaperSize.A3 } });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().pageSetup.paperSize, 8);
});

test('ExcelJS default and bounded row breaks import through both models without changing the input', async () => {
  const source = new Workbook();
  const sheet = source.addWorksheet('Data');
  const model = source.model;
  const input = model.worksheets[0];
  input.rowBreaks = [
    { id: 4, max: 16838, man: 1 },
    { id: 7, min: 2, max: 16838, man: 1 },
    { id: 9, min: 1, max: 7, man: 0 },
    { id: 11, max: 0, man: 1 },
  ];
  const original = structuredClone(input.rowBreaks);
  const expected = [
    { id: 4, min: 0, max: 16383, man: 1 },
    { id: 7, min: 2, max: 16383, man: 1 },
    { id: 9, min: 1, max: 7, man: 0 },
    { id: 11, min: 0, max: 0, man: 1 },
  ];
  const target = new Workbook();
  target.model = model;
  sheet.model = input;
  assert.deepEqual(input.rowBreaks, original);
  input.rowBreaks[1].min = 8;
  for (const book of [source, target]) {
    assert.deepEqual(book.getWorksheet().rowBreaks, expected);
    const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.deepEqual(loaded.getWorksheet().model.rowBreaks, expected);
    assert.equal(loaded.getWorksheet().rowCount, 0);
  }
});

test('the legacy row break exception is limited to imports and keeps model replacement atomic', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getRow(3).addPageBreak(1, 1);
  const cell = sheet.getCell('B2');
  cell.value = 'held';
  const model = book.model;
  const input = model.worksheets[0];
  for (const invalid of [
    { max: 16384 },
    { max: 16837 },
    { max: 16839 },
    { max: '16838' },
    { min: 16384 },
    { min: 5, max: 4 },
    { id: 0 },
    { man: 2 },
  ]) {
    input.rowBreaks = [
      { id: 4, max: 16838, man: 1 },
      { id: 5, max: 16838, man: 1, ...invalid },
    ];
    assert.throws(() => {
      book.model = model;
    }, RangeError);
    assert.throws(() => {
      sheet.model = input;
    }, RangeError);
    assert.equal(book.getWorksheet(), sheet);
    assert.equal(sheet.getCell('B2'), cell);
    assert.deepEqual(sheet.rowBreaks, [{ id: 3, min: 0, max: 0, man: 1 }]);
  }
  assert.throws(() => sheet.getRow(4).addPageBreak(1, 16839), RangeError);
  sheet.rowBreaks[0].max = 16838;
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
});

test('ExcelJS null margins mean omitted margins only when restoring workbook or worksheet models', async () => {
  for (const scope of ['workbook', 'worksheet']) {
    const book = new Workbook();
    book.addWorksheet('Print').getCell('A1').value = 'Title';
    const model = book.model;
    const tab = model.worksheets[0];
    let reads = 0;
    tab.pageSetup = {
      orientation: 'landscape',
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 0,
      fitToHeight: 0,
      firstPageNumber: 4,
      get margins() {
        reads++;
        return null;
      },
    };
    const copy = new Workbook();
    if (scope === 'workbook') copy.model = model;
    else copy.addWorksheet('Print').model = tab;
    assert.equal(reads, 1);
    const sheet = copy.getWorksheet();
    assert.equal(Object.hasOwn(sheet.pageSetup, 'margins'), false);
    assert.equal(sheet.pageSetup.orientation, 'landscape');
    assert.equal(sheet.getCell('A1').value, 'Title');
    const loaded = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    const page = loaded.getWorksheet().pageSetup;
    assert.equal(page.margins.left, 0.7);
    assert.equal(page.fitToWidth, 0);
    assert.equal(page.fitToHeight, 0);
    assert.equal(page.firstPageNumber, 4);
    assert.equal(page.paperSize, 9);
    assert.equal(page.orientation, 'landscape');
    page.margins.left = 1.25;
    const second = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
    assert.equal(second.getWorksheet().pageSetup.margins.left, 1.25);
  }
});

test('margin-free model restores preserve shared settings and reject malformed replacements', async () => {
  const source = new Workbook();
  source.addWorksheet('One');
  source.addWorksheet('Two');
  const input = source.model;
  const setup = { orientation: 'landscape', margins: null };
  for (const tab of input.worksheets) tab.pageSetup = setup;
  const copy = new Workbook();
  copy.model = input;
  const [first, second] = copy.worksheets;
  assert.equal(first.pageSetup, second.pageSetup);
  assert.notEqual(first.pageSetup, setup);
  second.pageSetup.orientation = 'portrait';
  assert.equal(first.pageSetup.orientation, 'portrait');
  assert.equal(setup.orientation, 'landscape');
  assert.equal(setup.margins, null);
  for (const margins of [false, '', [], { left: -1 }, { top: NaN }]) {
    setup.margins = margins;
    assert.throws(() => {
      copy.model = input;
    });
    assert.throws(() => {
      first.model = input.worksheets[0];
    });
    assert.equal(copy.getWorksheet(), first);
    assert.equal(first.pageSetup, second.pageSetup);
    assert.equal(first.pageSetup.orientation, 'portrait');
  }
  // Null margins are unset, so the usual ones apply.
  first.pageSetup.margins = null;
  assert.doesNotThrow(() => copy.model);
  await copy.xlsx.writeBuffer();
  const plain = source.addWorksheet('Plain', { pageSetup: { margins: null } });
  assert.equal(plain.pageSetup.margins.left, 0.7);
});

test('print titles accept either axis in either field, one range per axis', async () => {
  for (const [row, column, expected, xml] of [
    ['A:B', undefined, [undefined, 'A:B'], '$A:$B'],
    [undefined, '1:2', ['1:2', undefined], '$1:$2'],
    ['A:B', '3:4', ['3:4', 'A:B'], "$A:$B,'Titles'!$3:$4"],
    ['1:2', '$1:$2', ['1:2', undefined], '$1:$2'],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Titles');
    sheet.pageSetup.printTitlesRow = row;
    sheet.pageSetup.printTitlesColumn = column;
    const bytes = await book.xlsx.writeBuffer();
    assert.ok(strFromU8(unzipSync(bytes)['xl/workbook.xml']).includes(`'Titles'!${xml}<`));
    const { pageSetup } = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.deepEqual([pageSetup.printTitlesRow, pageSetup.printTitlesColumn], expected);
  }
});

test('two print title ranges on one axis stop both writers before any output', async () => {
  for (const [row, column] of [
    ['1:2', '3:4'],
    ['C:D', 'A:B'],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Titles');
    Object.assign(sheet.pageSetup, { printTitlesRow: row, printTitlesColumn: column });
    await assert.rejects(book.xlsx.writeBuffer(), {
      name: 'RangeError',
      message: 'Only one print title range per axis',
    });
    const writer = new stream.xlsx.WorkbookWriter();
    Object.assign(writer.addWorksheet('Titles').pageSetup, sheet.pageSetup);
    await assert.rejects(writer.commit(), { name: 'RangeError' });
    assert.equal(writer.stream.read()?.length ?? 0, 0);
  }
});

test('a reload keeps the printer settings ExcelJS reports and omits absent print options', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  Object.assign(sheet.pageSetup, { copies: 3, usePrinterDefaults: true, firstPageNumber: 5 });
  const page = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet()
    .pageSetup;
  assert.equal(page.copies, 3);
  assert.equal(page.usePrinterDefaults, true);
  assert.equal(page.useFirstPageNumber, true);
  assert.equal('showGridLines' in page, false);
  sheet.pageSetup.showGridLines = true;
  const printed = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet()
    .pageSetup;
  assert.equal(printed.showGridLines, true);
  assert.equal(printed.horizontalCentered, false);
});

// The element without a paper size means Letter. Without the element, the paper of the printer stays.
test('a sheet without page setup is saved without it', async () => {
  const sheetXml = async (book) =>
    strFromU8(unzipSync(await book.xlsx.writeBuffer())['xl/worksheets/sheet1.xml']);
  const source = new Workbook();
  source.addWorksheet('Plain').addRow([1]);
  const files = unzipSync(await source.xlsx.writeBuffer());
  const name = 'xl/worksheets/sheet1.xml';
  files[name] = strToU8(strFromU8(files[name]).replace(/<pageSetup[^>]*>/, ''));
  const load = () => new Workbook().xlsx.load(zipSync(files));

  const book = await load();
  const { pageSetup } = book.getWorksheet();
  assert.deepEqual(pageSetup, {
    fitToPage: false,
    margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
  });
  assert.doesNotMatch(await sheetXml(book), /<pageSetup/);
  assert.match(await sheetXml(book), /<pageMargins left="0.7"/);
  const copy = new Workbook();
  copy.model = book.model;
  assert.doesNotMatch(await sheetXml(copy), /<pageSetup/);

  // These have no effect in the element, or belong elsewhere.
  Object.assign(pageSetup, { draft: false, errors: 'displayed', showGridLines: true });
  Object.assign(pageSetup, { fitToPage: true, useFirstPageNumber: true, printArea: 'A1:B2' });
  assert.doesNotMatch(await sheetXml(book), /<pageSetup /);
  for (const change of [{ paperSize: 9 }, { orientation: 'portrait' }, { draft: true }]) {
    const edited = await load();
    Object.assign(edited.getWorksheet().pageSetup, change);
    const [[key, value]] = Object.entries(change);
    assert.match(
      await sheetXml(edited),
      new RegExp(`<pageSetup [^>]*${key}="${value === true ? 1 : value}"`),
    );
  }
  assert.match(await sheetXml(source), /<pageSetup [^>]*orientation="portrait"/);
});

test('an automatic first page number stays automatic after a save', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Print');
  Object.assign(sheet.pageSetup, { firstPageNumber: 0, useFirstPageNumber: false });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const page = copy.getWorksheet().pageSetup;
  assert.deepEqual([page.firstPageNumber, page.useFirstPageNumber], [0, false]);
  const again = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(again.getWorksheet().pageSetup.useFirstPageNumber, false);
});

test('a first page number without its flag has no effect after a save either', async () => {
  const book = new Workbook();
  book.addWorksheet('Print').pageSetup.firstPageNumber = 5;
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path]).replace(' useFirstPageNumber="1"', '');
  files[path] = strToU8(xml);
  const copy = await new Workbook().xlsx.load(zipSync(files));
  const page = copy.getWorksheet().pageSetup;
  assert.deepEqual([page.firstPageNumber, page.useFirstPageNumber], [5, false]);
  const saved = unzipSync(await copy.xlsx.writeBuffer());
  assert.match(strFromU8(saved[path]), / useFirstPageNumber="0"/);
});
