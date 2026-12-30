import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, ModelContainer, ValueType as T, stream } from '@thegu/excelts';
import { Readable } from 'node:stream';
import { strFromU8, unzipSync } from 'fflate';
import { localeBytes } from './accounting-fixture.mjs';

const ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rel = (Id, kind, Target) => ({ Id, Type: ns + '/' + kind, Target });
function fixture() {
  const sheet = {
    sheetNo: '8',
    rows: [
      null,
      {
        number: 2,
        cells: [
          { address: 'A2', type: T.String, value: 0 },
          null,
          { address: 'B2', type: T.Number, value: 1, styleId: 1 },
          {
            address: 'C2',
            type: T.Formula,
            shareType: 'shared',
            si: '0',
            formula: 'B2',
            result: 1,
            ref: 'C2:D2',
          },
          { address: 'D2', type: T.Formula, shareType: 'shared', si: '0', result: 2 },
        ],
      },
    ],
    hyperlinks: [{ address: 'A2', rId: 'external' }],
  };
  return {
    properties: { date1904: true },
    sheets: [
      { id: 2, name: 'Report', state: 'hidden', rId: 'b' },
      { id: 1, name: 'Totals', state: 'visible', rId: 'a' },
    ],
    workbookRels: [
      rel('a', 'worksheet', 'worksheets/sheet1.xml'),
      rel('b', 'worksheet', '/xl/worksheets/sheet8.xml'),
    ],
    worksheetHash: {
      'xl/worksheets/sheet1.xml': { sheetNo: 1, rows: [] },
      'xl/worksheets/sheet8.xml': sheet,
    },
    worksheetRels: {
      8: [{ ...rel('external', 'hyperlink', 'https://example.org'), TargetMode: 'External' }],
    },
    definedNames: [
      { name: '_xlnm.Print_Area', localSheetId: 0, ranges: ["'Report'!$A$1:$D$2"] },
      { name: '_xlnm.Print_Titles', localSheetId: 0, ranges: ["'Report'!$A:$B", "'Report'!$1:$2"] },
      { name: 'Sales', ranges: ['Report!$B$2'], hidden: false, comment: 'Income' },
    ],
    sharedStrings: { values: ['Website'], count: 1 },
    styles: {
      getStyleModel(id) {
        if (id === 1) return { numFmt: 'yyyy-mm-dd' };
      },
    },
    media: [],
  };
}
test('reconciliation retains typed hyperlink labels without stringifying unsupported sources', () => {
  for (const value of [0, false, true, 12.5]) {
    const model = fixture();
    const source = model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1].cells[0];
    source.value = value;
    source.type = typeof value === 'boolean' ? T.Boolean : T.Number;
    new Workbook().xlsx.reconcile(model);
    const cell = model.worksheets[0].rows[0].cells[0];
    assert.equal(cell.type, T.Hyperlink);
    assert.equal(cell.text, value);
    assert.equal(cell.hyperlink, 'https://example.org');
  }
  for (const [source, expected] of [
    [{ type: T.Null }, ''],
    [{ type: T.Null, value: null }, ''],
    [{ type: T.Number, value: 1, styleId: 1 }, new Date(Date.UTC(1904, 0, 2))],
    [{ type: T.Error, value: { error: '#REF!' } }, { error: '#REF!' }],
    [
      { type: T.RichText, value: { richText: [{ text: 'Help' }] } },
      { richText: [{ text: 'Help' }] },
    ],
  ]) {
    const model = fixture();
    model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1].cells[0] = { address: 'A2', ...source };
    new Workbook().xlsx.reconcile(model);
    assert.deepEqual(model.worksheets[0].rows[0].cells[0].text, expected);
  }
  // As in ExcelJS, the result becomes the label and the expression stays.
  for (const [result, text] of [
    [3, 3],
    [undefined, ''],
  ]) {
    const model = fixture();
    const cells = model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1].cells;
    cells[0] = { address: 'A2', type: T.Formula, formula: '1+2', result };
    new Workbook().xlsx.reconcile(model);
    const { type, hyperlink, ...cell } = model.worksheets[0].rows[0].cells[0];
    assert.equal(type, T.Hyperlink);
    assert.equal(hyperlink, 'https://example.org');
    assert.deepEqual(cell, { address: 'A2', formula: '1+2', text });
  }
  const uncoercible = { toString: null };
  for (const record of [
    { type: T.Number, value: NaN },
    { type: T.Number, value: null },
    { type: T.RichText, value: uncoercible },
    { type: T.Formula, formula: '1+2', result: uncoercible },
  ]) {
    const model = fixture();
    model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1].cells[0] = { address: 'A2', ...record };
    assert.throws(() => new Workbook().xlsx.reconcile(model), { code: 'UNSUPPORTED' });
  }
});

test('reconciliation converts compact print names to full-grid rectangles', () => {
  const model = fixture();
  model.definedNames[0].ranges = ["'Report'!$B:$D", "'Report'!$2:$4"];
  new Workbook().xlsx.reconcile(model);
  assert.equal(model.worksheets[0].pageSetup.printArea, 'B1:D1048576&&A2:XFD4');
});

test('reconciliation binds sheet order and print settings and resolves cell records', () => {
  for (const { xlsx } of [new Workbook(), new ModelContainer()]) {
    const model = fixture();
    assert.equal(xlsx.reconcile(model, {}), undefined);
    assert.deepEqual(
      model.worksheets.map((s) => [s.id, s.name, s.state]),
      [
        [2, 'Report', 'hidden'],
        [1, 'Totals', 'visible'],
      ],
    );
    assert.deepEqual(model.definedNames, [
      { name: 'Sales', ranges: ['Report!$B$2'], hidden: false, comment: 'Income' },
    ]);
    const [sheet] = model.worksheets;
    assert.deepEqual(sheet.pageSetup, {
      printArea: 'A1:D2',
      printTitlesRow: '1:2',
      printTitlesColumn: 'A:B',
    });
    const [a, b, c, d] = sheet.rows[0].cells;
    assert.equal(a.type, T.Hyperlink);
    assert.equal(a.hyperlink, 'https://example.org');
    assert.equal(a.text, 'Website');
    assert.equal(b.type, T.Date);
    assert.equal(b.value.toISOString(), '1904-01-02T00:00:00.000Z');
    assert.equal(c.formula, 'B2');
    assert.equal(d.sharedFormula, 'C2');
    for (const key of ['styles', 'workbookRels', 'sharedStrings', 'worksheetHash', 'worksheetRels'])
      assert.ok(!(key in model));
  }
});
test('reconciliation accepts standalone XML parser results for names, relationships and strings', async () => {
  const { xlsx } = new Workbook();
  const input = (xml) => Readable.from([Buffer.from(xml)]);
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const model = {
    ...(await xlsx.parseWorkbook(
      input(
        `<workbook xmlns="${main}" xmlns:r="${ns}"><sheets><sheet name="First" sheetId="1" r:id="a"/></sheets></workbook>`,
      ),
    )),
    workbookRels: await xlsx.parseRels(
      input(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="a" Type="${ns}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      ),
    ),
    sharedStrings: await xlsx.parseSharedStrings(
      input(`<sst xmlns="${main}"><si><t>Value</t></si></sst>`),
    ),
    worksheetHash: {
      'xl/worksheets/sheet1.xml': {
        sheetNo: '1',
        rows: [{ number: 1, cells: [{ address: 'A1', value: 0, type: T.String }] }],
      },
    },
  };
  xlsx.reconcile(model);
  assert.equal(model.worksheets[0].rows[0].cells[0].value, 'Value');
});
test('reconciliation reads an East Asian built-in format as a date', async () => {
  const bytes = await localeBytes({ Workbook }, true, [27, 59]);
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles: 'cache' });
  for await (const sheet of reader) for await (const row of sheet) assert.ok(row);
  const model = fixture();
  model.styles = reader.styles;
  const row = model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1];
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  const styleId = (address) => Number(xml.match(new RegExp(`r="${address}"[^>]* s="(\\d+)"`))[1]);
  row.cells[2].styleId = styleId('A1');
  row.cells[3].styleId = styleId('A2');
  new Workbook().xlsx.reconcile(model);
  const [, b, c] = model.worksheets[0].rows[0].cells;
  assert.equal(b.type, T.Date);
  assert.equal(b.value.toISOString(), '1904-01-02T00:00:00.000Z');
  assert.equal(c.result, 1);
});
test('failed reconciliation leaves the source records and owner intact', () => {
  const book = new Workbook();
  const keep = book.addWorksheet('Keep');
  for (const mutate of [
    (m) => (m.workbookRels[1].Target = '../../other.xml'),
    (m) => (m.workbookRels[1].TargetMode = 'External'),
    (m) => (m.workbookRels[0].Id = 'b'),
    (m) => (m.worksheetRels[8] = []),
    (m) => (m.sharedStrings.values = []),
    (m) => (m.sheets[1].rId = 'missing'),
  ]) {
    const model = fixture();
    mutate(model);
    const before = JSON.stringify(model);
    assert.throws(() => book.xlsx.reconcile(model));
    assert.equal(JSON.stringify(model), before);
    assert.equal(book.getWorksheet(), keep);
  }
});
test('reconciliation enforces record limits, cancellation and ambiguous cell failures', () => {
  const { xlsx } = new Workbook();
  for (const limit of ['maxWorksheets', 'maxCells', 'maxRelationships', 'maxDefinedRanges']) {
    const model = fixture();
    assert.throws(() => xlsx.reconcile(model, { limits: { [limit]: 1 } }), {
      code: 'LIMIT',
      limit,
    });
    assert.ok(model.worksheetHash);
    assert.equal(model.worksheets, undefined);
  }
  assert.throws(() => xlsx.reconcile(fixture(), { signal: AbortSignal.abort() }), {
    code: 'ABORTED',
  });
  for (const mutate of [
    (row) => row.cells.push({ ...row.cells[0] }),
    (row) => {
      row.cells[2].address = 'B3';
    },
    (row) => {
      row.cells[0].value = -1;
    },
  ]) {
    const model = fixture();
    mutate(model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1]);
    assert.throws(() => xlsx.reconcile(model));
    assert.ok(model.worksheetHash);
  }
});
test('raw picture relationships, rich strings, differential styles and cell comments resolve together', () => {
  const { xlsx } = new Workbook(),
    model = fixture();
  const sheet = model.worksheetHash['xl/worksheets/sheet8.xml'];
  const value = { richText: [{ text: 'styled', font: { bold: true } }] };
  sheet.rows[1].cells.push({ address: 'E2', type: T.String, value: 1 });
  model.sharedStrings.values.push(value);
  sheet.drawing = { rId: 'drawing' };
  sheet.background = { rId: 'bg' };
  sheet.tables = [{ rId: 'table' }];
  sheet.conditionalFormattings = [{ rules: [{ dxfId: 0 }] }];
  model.styles.getDxfStyle = () => ({ font: { bold: true } });
  model.worksheetRels[8].push(
    rel('drawing', 'drawing', '../drawings/drawing1.xml'),
    rel('bg', 'image', '../media/image1.png'),
    rel('table', 'table', '../tables/table1.xml'),
    rel('note', 'comments', '../comments8.xml'),
    rel('shapes', 'vmlDrawing', '../drawings/vmlDrawing8.vml'),
  );
  model.comments = {
    '../comments8.xml': { comments: [{ ref: 'B2', note: { texts: [{ text: 'Note' }] } }] },
  };
  model.vmlDrawings = { '../drawings/vmlDrawing8.vml': { comments: [{ editAs: 'absolute' }] } };
  model.tables = { '../tables/table1.xml': { name: 'Table1', columns: [{ dxfId: 0 }] } };
  model.media = [{ type: 'image', name: 'image1', extension: 'png', buffer: Uint8Array.of(1, 2) }];
  model.mediaIndex = { 'image1.png': 0 };
  model.drawings = {
    drawing1: {
      anchors: [
        {
          range: { tl: { col: 1, row: 1 }, br: { col: 2, row: 2 } },
          picture: { rId: 'image', hyperlinks: { rId: 'jump' } },
        },
      ],
    },
  };
  model.drawingRels = {
    drawing1: [
      rel('image', 'image', '../media/image1.png'),
      rel('jump', 'hyperlink', 'https://example.org'),
    ],
  };
  xlsx.reconcile(model);
  const [record] = model.worksheets;
  assert.equal(record.media[0].imageId, 0);
  assert.deepEqual(record.media[0].hyperlinks, { hyperlink: 'https://example.org' });
  assert.deepEqual(record.media[1], { type: 'background', imageId: 0 });
  assert.equal(record.tables[0].columns[0].style.font.bold, true);
  assert.equal(record.conditionalFormattings[0].rules[0].style.font.bold, true);
  assert.equal(record.rows[0].cells[1].comment.note.editAs, 'absolute');
  assert.equal(record.rows[0].cells[4].type, T.RichText);
  assert.deepEqual(record.rows[0].cells[4].value, value);
});

test('reconciliation matches followers within reversed local formula bounds', () => {
  const model = fixture();
  const cells = model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1].cells;
  cells[3].ref = 'D2:C2';
  new Workbook().xlsx.reconcile(model, {});
  const row = model.worksheets[0].rows[0];
  assert.equal(row.cells[2].ref, 'C2:D2');
  assert.equal(row.cells[3].sharedFormula, 'C2');
});

test('reconciliation places shared formulas like the package readers', () => {
  const read = (...edits) => {
    const model = fixture();
    const { cells } = model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1];
    for (const [index, edit] of edits) Object.assign(cells[index], edit);
    new Workbook().xlsx.reconcile(model, {});
    return JSON.parse(JSON.stringify(model.worksheets[0].rows[0].cells.slice(2)));
  };
  const master = { address: 'C2', type: T.Formula, formula: 'B2', result: 1 };
  const shared = { ...master, shareType: 'shared' };
  const follower = { address: 'D2', type: T.Formula, result: 2 };
  assert.deepEqual(read([3, { ref: 'C2:C4', formula: '=B2' }]), [
    { ...shared, ref: 'C2:C4' },
    { ...follower, formula: 'C2' },
  ]);
  assert.deepEqual(read([3, { ref: 'A1:B1' }]), [
    { ...shared, ref: 'C2:D2' },
    { ...follower, sharedFormula: 'C2' },
  ]);
  assert.deepEqual(read([4, { si: '8' }]), [
    { ...shared, ref: 'C2:D2' },
    { address: 'D2', type: T.Number, value: 2 },
  ]);
  const array = { shareType: 'array', ref: undefined, si: undefined };
  assert.deepEqual(read([3, array], [4, { si: undefined, shareType: undefined, formula: 'A2' }]), [
    { ...master, shareType: 'array', ref: 'C2' },
    { ...follower, formula: 'A2' },
  ]);
});

test('reconciliation leaves cells and rows unstyled when their style has no record', () => {
  const model = fixture();
  const [, row] = model.worksheetHash['xl/worksheets/sheet8.xml'].rows;
  row.styleId = 7;
  row.cells[2].styleId = 8;
  new Workbook().xlsx.reconcile(model, {});
  const [record] = model.worksheets[0].rows;
  assert.deepEqual(record.style, {});
  assert.deepEqual(record.cells[1], { address: 'B2', type: T.Number, value: 1 });
  const bare = fixture();
  delete bare.styles;
  assert.throws(() => new Workbook().xlsx.reconcile(bare, {}), { code: 'DATA' });
});

test('translated followers in reconciled records count against the text budget', () => {
  const model = fixture();
  const { cells } = model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1];
  cells[3].ref = 'C2';
  const options = { limits: { maxText: 1 } };
  assert.throws(() => new Workbook().xlsx.reconcile(model, options), {
    code: 'LIMIT',
    limit: 'maxText',
  });
});

test('reconciliation normalizes an array master without creating shared followers', () => {
  const model = fixture();
  const cells = model.worksheetHash['xl/worksheets/sheet8.xml'].rows[1].cells;
  cells[3] = {
    address: 'C2',
    type: T.Formula,
    shareType: 'array',
    ref: 'D2:C2',
    formula: 'A2:B2',
    result: 1,
  };
  cells[4] = { address: 'D2', type: T.Number, value: 2 };
  new Workbook().xlsx.reconcile(model, {});
  const row = model.worksheets[0].rows[0];
  assert.equal(row.cells[2].ref, 'C2:D2');
  assert.equal(row.cells[3].value, 2);
});
