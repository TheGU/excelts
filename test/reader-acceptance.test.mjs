import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { Workbook, stream } from 'excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const sheetPath = 'xl/worksheets/sheet1.xml';
const png = Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10]);
const rel = (id, type, target, external = false) =>
  `<Relationship Id="${id}" Type="${type.includes(':') ? type : office + '/' + type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;

// Each case edits the parts of one ordinary workbook. Its cells, styles,
// picture, note, table and link must survive whatever is added around them.
async function pack(edit = () => {}) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.addRow(['Name', 'Qty']);
  sheet.addRow(['Pen', 2]).getCell(2).numFmt = '0.00';
  sheet.getCell('A3').value = { text: 'Site', hyperlink: 'https://example.org/' };
  sheet.getCell('A1').note = 'Check';
  sheet.addTable({ name: 'Items', ref: 'D1', columns: [{ name: 'Item' }], rows: [['Ink']] });
  sheet.addImage(book.addImage({ extension: 'png', buffer: png }), 'F1:G3');
  book.addWorksheet('Other').getCell('A1').value = 'Last';
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const change = (name, from, to) => {
    const xml = strFromU8(parts[name]);
    const changed = xml.replace(from, () => to);
    assert.notEqual(changed, xml, name);
    parts[name] = strToU8(changed);
  };
  const add = (name, xml) => (parts[name] = strToU8(xml));
  edit({ parts, change, add });
  return zipSync(parts);
}

function check(book, { images = 1 } = {}) {
  assert.deepEqual(
    book.worksheets.map((sheet) => sheet.name),
    ['Data', 'Other'],
  );
  const sheet = book.getWorksheet('Data');
  assert.deepEqual(sheet.getRow(2).values.slice(1, 3), ['Pen', 2]);
  assert.equal(sheet.getCell('B2').numFmt, '0.00');
  assert.equal(sheet.getCell('A3').hyperlink, 'https://example.org/');
  assert.equal(sheet.getCell('A1').note, 'Check');
  assert.equal(sheet.getTable('Items').ref, 'D1');
  assert.equal(sheet.getImages().length, images);
  assert.equal(book.getWorksheet('Other').getCell('A1').value, 'Last');
}

async function rows(bytes, options) {
  const result = [];
  for await (const sheet of new stream.xlsx.WorkbookReader(Readable.from([bytes]), options))
    for await (const row of sheet) result.push([sheet.name, row.getCell(1).value]);
  return result;
}

async function accepts(edit, expected) {
  const bytes = await pack(edit);
  const book = await new Workbook().xlsx.load(bytes);
  check(book, expected);
  check(await new Workbook().xlsx.load(await book.xlsx.writeBuffer()), expected);
  assert.deepEqual(await rows(bytes), [
    ['Data', 'Name'],
    ['Data', 'Pen'],
    ['Data', 'Site'],
    ['Other', 'Last'],
  ]);
  return book;
}

test('unknown workbook parts, relationships and sections are skipped', async () => {
  await accepts(({ change, add }) => {
    change(
      'xl/_rels/workbook.xml.rels',
      '</Relationships>',
      rel(
        'x1',
        'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
        'vbaProject.bin',
      ) +
        rel('x2', 'externalLink', 'externalLinks/externalLink1.xml') +
        rel('x3', 'calcChain', 'calcChain.xml') +
        rel('x4', 'customXml', '../customXml/item1.xml') +
        rel('x5', 'pivotCacheDefinition', 'pivotCache/missing.xml') +
        rel('x6', 'urn:future:thing', 'https://example.org/', true) +
        '</Relationships>',
    );
    change(
      '_rels/.rels',
      '</Relationships>',
      rel('x1', 'custom-properties', 'docProps/custom.xml') +
        rel('x2', 'urn:digital-signature:origin', '_xmlsignatures/origin.sigs') +
        '</Relationships>',
    );
    for (const name of ['xl/vbaProject.bin', 'xl/calcChain.xml', 'customXml/item1.xml'])
      add(name, 'not <xml');
    add('docProps/custom.xml', '<Properties/>');
    change(
      'xl/workbook.xml',
      '</workbook>',
      '<externalReferences><externalReference r:id="x2"/></externalReferences><pivotCaches/>' +
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x15"/></mc:AlternateContent>' +
        '<extLst><ext uri="{0}"><future/></ext></extLst></workbook>',
    );
  });
});

test('unknown worksheet sections, controls and printer settings are skipped', async () => {
  await accepts(({ change }) => {
    change(
      'xl/worksheets/_rels/sheet1.xml.rels',
      '</Relationships>',
      rel('x1', 'printerSettings', '../printerSettings/missing.bin') +
        rel('x2', 'control', '../activeX/activeX1.xml') +
        '</Relationships>',
    );
    change(
      sheetPath,
      '</worksheet>',
      '<sheetCalcPr fullCalcOnLoad="1"/><protectedRanges><protectedRange sqref="A1" name="R"/></protectedRanges>' +
        '<scenarios><scenario name="S"/></scenarios><ignoredErrors><ignoredError sqref="A1"/></ignoredErrors>' +
        '<oleObjects><oleObject r:id="x2"/></oleObjects><controls><control r:id="x2"/></controls>' +
        '<extLst><ext uri="{0}"><s:sparklines xmlns:s="urn:s"><s:one/></s:sparklines></ext></extLst></worksheet>',
    );
    change(sheetPath, '</row>', '<extLst><ext/></extLst></row>');
  });
});

test('chart and dialog sheets give no worksheet and names keep their tab positions', async () => {
  const book = await accepts(({ change, add }) => {
    change(
      'xl/_rels/workbook.xml.rels',
      '</Relationships>',
      rel('c1', 'chartsheet', 'chartsheets/sheet1.xml') +
        rel('c2', 'dialogsheet', 'dialogsheets/sheet1.xml') +
        '</Relationships>',
    );
    add('xl/chartsheets/sheet1.xml', '<chartsheet/>');
    change('xl/workbook.xml', '<sheets>', '<sheets><sheet name="Chart" sheetId="7" r:id="c1"/>');
    change(
      'xl/workbook.xml',
      '<sheet name="Other"',
      '<sheet name="Dialog" sheetId="8" r:id="c2"/><sheet name="Other"',
    );
    change(
      'xl/workbook.xml',
      '</sheets>',
      '</sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="1">Data!$A$1:$B$2</definedName>' +
        '<definedName name="_xlnm.Print_Area" localSheetId="0">Chart!$A$1</definedName></definedNames>',
    );
  });
  assert.equal(book.getWorksheet('Data').pageSetup.printArea, 'A1:B2');
  assert.equal(book.getWorksheet('Other').pageSetup.printArea, undefined);
});

test('window tab indexes follow the sheets that remain after skipped tabs', async () => {
  const load = async (tabs, window, state = '') =>
    new Workbook().xlsx.load(
      await pack(({ change, add }) => {
        change(
          'xl/_rels/workbook.xml.rels',
          '</Relationships>',
          rel('c1', 'chartsheet', 'chartsheets/sheet1.xml') + '</Relationships>',
        );
        add('xl/chartsheets/sheet1.xml', '<chartsheet/>');
        if (tabs === 'first')
          change('xl/workbook.xml', '<sheets>', '<sheets><sheet name="C" sheetId="7" r:id="c1"/>');
        if (tabs === 'middle')
          change(
            'xl/workbook.xml',
            '<sheet name="Other"',
            '<sheet name="C" sheetId="7" r:id="c1"/><sheet name="Other"',
          );
        if (state) change('xl/workbook.xml', 'name="Data"', `name="Data" state="${state}"`);
        change(
          'xl/workbook.xml',
          '<sheets>',
          `<bookViews><workbookView ${window}/></bookViews><sheets>`,
        );
      }),
    );
  const window = async (...args) => {
    const [view] = (await load(...args)).views;
    return [view.activeTab, view.firstSheet];
  };
  assert.deepEqual(await window('middle', 'activeTab="2" firstSheet="2"'), [1, 1]);
  assert.deepEqual(await window('first', 'activeTab="1" firstSheet="2"'), [0, 1]);
  // A skipped or missing target moves to the nearest remaining tab.
  assert.deepEqual(await window('first', 'activeTab="0" firstSheet="9"'), [0, 1]);
  assert.deepEqual(await window('middle', 'activeTab="1"', 'hidden'), [1, undefined]);
  // Nothing was skipped, so the file's values stay.
  assert.deepEqual(await window('none', 'activeTab="7" firstSheet="9"'), [7, 9]);
});

test('the time limit and cancellation are checked while unusable records are skipped', async () => {
  const count = 64000;
  const bytes = await pack(({ change }) => {
    change(
      'xl/workbook.xml',
      '</sheets>',
      `</sheets><definedNames>${'<definedName/>'.repeat(count)}</definedNames>`,
    );
    change(
      sheetPath,
      '</worksheet>',
      `<rowBreaks>${'<brk/>'.repeat(count)}</rowBreaks></worksheet>`,
    );
  });
  const counted = () => {
    const signal = new AbortController().signal;
    const calls = { value: 0 };
    Object.defineProperty(signal, 'aborted', { get: () => (calls.value++, false) });
    return { signal, calls };
  };
  const load = counted();
  await new Workbook().xlsx.load(bytes, { signal: load.signal });
  assert.ok(load.calls.value >= (2 * count) / 64, String(load.calls.value));
  const streamed = counted();
  await rows(bytes, { signal: streamed.signal });
  assert.ok(streamed.calls.value >= count / 64, String(streamed.calls.value));
});

test('defined names that the model cannot represent are skipped one by one', async () => {
  const book = await accepts(({ change }) => {
    const names = [
      ['_xlnm._FilterDatabase" localSheetId="0', '#REF!'],
      ['_xlnm.Print_Area" localSheetId="0', '#REF!'],
      ['_xlnm.Print_Titles" localSheetId="9', 'Data!$1:$1'],
      ['External', '[1]Sheet1!$A$1'],
      ['Matrix', '{1,2;3,4}'],
      ['Broken', '#REF!'],
      ['Kept', 'Data!$B$2'],
    ];
    change(
      'xl/workbook.xml',
      '</sheets>',
      '</sheets><definedNames>' +
        names.map(([name, ref]) => `<definedName name="${name}">${ref}</definedName>`).join('') +
        '</definedNames>',
    );
  });
  assert.deepEqual(book.definedNames.model, [{ name: 'Kept', ranges: ['Data!$B$2'] }]);
  assert.equal(book.getWorksheet('Data').pageSetup.printArea, undefined);
});

test('charts, shapes and unusual anchors leave the pictures of a drawing intact', async () => {
  const drawing = 'xl/drawings/drawing1.xml';
  const from =
    '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>-5</xdr:colOff><xdr:row>1</xdr:row></xdr:from>';
  const to = '<xdr:to><xdr:col>2</xdr:col><xdr:row>4</xdr:row></xdr:to>';
  const book = await accepts(
    ({ parts, change }) => {
      const [picture] = strFromU8(parts[drawing]).match(/<xdr:pic>.*<\/xdr:pic>/s);
      const objects = ['sp', 'grpSp', 'graphicFrame', 'cxnSp', 'contentPart']
        .map((name) => `<xdr:${name}><xdr:nested/></xdr:${name}>`)
        .map((xml) => `<xdr:twoCellAnchor>${from}${to}${xml}<xdr:clientData/></xdr:twoCellAnchor>`);
      change(
        drawing,
        '</xdr:wsDr>',
        objects.join('') +
          `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/>${picture}</xdr:absoluteAnchor>` +
          '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice/></mc:AlternateContent>' +
          `<xdr:twoCellAnchor>${from}${to}${picture}<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
      );
      change(
        'xl/drawings/_rels/drawing1.xml.rels',
        '</Relationships>',
        rel('c1', 'chart', '../charts/chart1.xml') + '</Relationships>',
      );
    },
    { images: 2 },
  );
  const [, second] = book.getWorksheet('Data').getImages();
  assert.deepEqual([second.range.tl.nativeCol, second.range.tl.nativeColOff], [1, 0]);
});

test('pictures inside groups and alternate content keep their anchors, as in ExcelJS', async () => {
  const drawing = 'xl/drawings/drawing1.xml';
  const mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
  const either = (choice, fallback) =>
    `<mc:AlternateContent ${mc}><mc:Choice Requires="a14">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
  const book = await accepts(
    ({ parts, change }) => {
      const [picture] = strFromU8(parts[drawing]).match(/<xdr:pic>.*<\/xdr:pic>/s);
      const anchor = (col, body) =>
        `<xdr:twoCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:row>1</xdr:row></xdr:from>` +
        `<xdr:to><xdr:col>${col + 1}</xdr:col><xdr:row>4</xdr:row></xdr:to>${body}<xdr:clientData/></xdr:twoCellAnchor>`;
      const other = picture.replace(/r:embed="[^"]*"/, 'r:embed="second"');
      const lost = picture.replace(/r:embed="[^"]*"/, 'r:embed="lost"');
      parts['xl/media/image2.png'] = png;
      change(
        'xl/drawings/_rels/drawing1.xml.rels',
        '</Relationships>',
        rel('second', 'image', '../media/image2.png') + '</Relationships>',
      );
      change(
        drawing,
        '</xdr:wsDr>',
        // The last usable picture of an anchor wins.
        anchor(
          1,
          `<xdr:grpSp><xdr:grpSp>${picture}</xdr:grpSp>${other}<xdr:sp/>${lost}</xdr:grpSp>`,
        ) +
          anchor(2, either(other, picture)) +
          anchor(3, either(other, '<xdr:sp/>')) +
          // Whole anchors in both branches are two placements.
          either(anchor(4, picture), anchor(5, other)) +
          '</xdr:wsDr>',
      );
    },
    { images: 6 },
  );
  assert.deepEqual(
    book
      .getWorksheet('Data')
      .getImages()
      .slice(1)
      .map(({ imageId, range }) => [Number(imageId), range.tl.nativeCol]),
    [
      [1, 1],
      [0, 2],
      [1, 3],
      [0, 4],
      [1, 5],
    ],
  );
});

test('controls and malformed shapes in a legacy drawing do not affect the notes', async () => {
  const vml = 'xl/drawings/vmlDrawing1.vml';
  await accepts(({ change }) =>
    change(
      vml,
      '</xml>',
      '<v:shape id="b"><x:ClientData ObjectType="Button"><x:Row>0</x:Row></x:ClientData></v:shape>' +
        '<v:shape id="n"><x:ClientData ObjectType="Note"><x:Row>none</x:Row></x:ClientData></v:shape>' +
        '<v:shape id="e"/><v:group><v:rect/></v:group></xml>',
    ),
  );
  // A drawing without comments holds only controls or header pictures.
  const bytes = await pack(({ change }) =>
    change('xl/worksheets/_rels/sheet1.xml.rels', /<Relationship [^>]*\/comments"[^>]*\/>/, ''),
  );
  const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet('Data');
  assert.equal(sheet.getCell('A1').value, 'Name');
  assert.equal(sheet.getCell('A1').note, undefined);
});

test('missing optional parts and content types do not prevent a load', async () => {
  await accepts(({ parts }) => {
    delete parts['docProps/core.xml'];
    delete parts['docProps/app.xml'];
    delete parts['xl/theme/theme1.xml'];
    delete parts['[Content_Types].xml'];
  });
  const bytes = await pack(({ parts, change }) => {
    delete parts['xl/styles.xml'];
    change(sheetPath, / s="\d+"/g, '');
  });
  const book = await new Workbook().xlsx.load(bytes);
  assert.equal(book.getWorksheet('Data').getCell('B2').value, 2);
});

test('odd style attributes and records keep the formatting the model supports', async () => {
  const book = await accepts(({ change }) => {
    change('xl/styles.xml', '<fonts ', '<fonts x14ac:knownFonts="1" xmlns:x14ac="urn:x" ');
    change('xl/styles.xml', '</font>', '<future val="1"/><color rgb="nonsense"/></font>');
    change(
      'xl/styles.xml',
      '</cellXfs>',
      '<xf fontId="99" fillId="99" applyFont="maybe"/></cellXfs>',
    );
    change('xl/styles.xml', '</styleSheet>', '<extLst><ext/></extLst><future/></styleSheet>');
  });
  assert.equal(book.getWorksheet('Data').getCell('B2').numFmt, '0.00');
});

test('settings outside the model are skipped without the ones next to them', async () => {
  const book = await accepts(({ change }) => {
    change(
      sheetPath,
      '</sheetData>',
      '</sheetData><dataValidations>' +
        '<dataValidation type="future" sqref="B2"><formula1>1</formula1></dataValidation>' +
        '<dataValidation type="whole" operator="equal" sqref="B3"><formula1>1</formula1></dataValidation></dataValidations>' +
        '<conditionalFormatting sqref="B2"><cfRule type="future" priority="1"/>' +
        '<cfRule type="expression" priority="2"><formula>TRUE</formula></cfRule></conditionalFormatting>',
    );
  });
  const sheet = book.getWorksheet('Data');
  assert.deepEqual(Object.keys(sheet.dataValidations.model), ['B3']);
  assert.deepEqual(
    sheet.conditionalFormattings.flatMap((group) => group.rules.map((rule) => rule.type)),
    ['expression'],
  );
});

test('unsafe targets are never followed and required sheets still fail', async () => {
  await accepts(
    ({ change }) =>
      change(
        'xl/drawings/_rels/drawing1.xml.rels',
        /Target="[^"]*"/,
        'Target="../../../secret.png"',
      ),
    { images: 0 },
  );
  const book = new Workbook();
  const keep = book.addWorksheet('Keep');
  for (const target of ['../../../secret.xml', 'worksheets/missing.xml']) {
    const bytes = await pack(({ change }) =>
      change('xl/_rels/workbook.xml.rels', 'worksheets/sheet1.xml', target),
    );
    await assert.rejects(book.xlsx.load(bytes), { code: 'PACKAGE' });
  }
  await assert.rejects(book.xlsx.load(zipSync({ mimetype: strToU8('x') })), { code: 'PACKAGE' });
  assert.equal(book.getWorksheet(), keep);
});

test('skipped parts still pass through the archive budgets and integrity checks', async () => {
  const large = 'x'.repeat(100_000);
  const bytes = await pack(({ add }) => add('customXml/item1.xml', large));
  const book = new Workbook();
  const keep = book.addWorksheet('Keep');
  for (const limit of ['maxEntryBytes', 'maxExpandedBytes'])
    await assert.rejects(book.xlsx.load(bytes, { limits: { [limit]: 90_000 } }), {
      code: 'LIMIT',
      limit,
    });
  const parts = unzipSync(bytes);
  const stored = zipSync(parts, { level: 0 });
  stored[Buffer.from(stored).indexOf('xxxxxxxx')] ^= 1;
  await assert.rejects(book.xlsx.load(stored), { code: 'ARCHIVE' });
  assert.equal(book.getWorksheet(), keep);
});

test('a what-if data table keeps the value it computed', async () => {
  const bytes = await pack(({ change }) =>
    change(sheetPath, '<v>2</v>', '<f t="dataTable" ref="B2:B4" r1="C1"/><v>2</v>'),
  );
  check(await new Workbook().xlsx.load(bytes));
});

test('missing strings, missing styles and repeated cells stay errors', async () => {
  const book = new Workbook();
  const keep = book.addWorksheet('Keep');
  for (const [from, to] of [
    ['<v>0</v>', '<v>9999</v>'],
    [/ s="\d+"/, ' s="9999"'],
    ['r="B1"', 'r="A1"'],
    ['r="B1"', 'r="1B"'],
  ]) {
    const bytes = await pack(({ change }) => change(sheetPath, from, to));
    await assert.rejects(book.xlsx.load(bytes), { code: 'DATA' }, String(to));
  }
  assert.equal(book.getWorksheet(), keep);
});

test('maxRows and maxCols stop at the first excess record with the ExcelJS messages', async () => {
  const source = new Workbook();
  const sheet = source.addWorksheet('Grid');
  for (let i = 0; i < 12; i++) sheet.addRow(Array.from({ length: i === 9 ? 16 : 3 }, () => i));
  const bytes = await source.xlsx.writeBuffer();
  const book = new Workbook();
  const keep = book.addWorksheet('Keep');
  const rejects = (options, message) =>
    assert.rejects(book.xlsx.load(bytes, options), {
      name: 'XlsxReadError',
      code: 'LIMIT',
      message,
    });
  await rejects({ maxRows: 10 }, 'Max row count (10) exceeded');
  await rejects({ maxCols: 15 }, 'Max column count (15) exceeded');
  await rejects({ maxRows: 5, maxCols: 15 }, 'Max row count (5) exceeded');
  await assert.rejects(book.xlsx.read(Readable.from([bytes]), { maxRows: 11 }), {
    message: 'Max row count (11) exceeded',
  });
  assert.equal(book.getWorksheet(), keep);
  // Parsing stops at the row, before the damaged end of the sheet.
  const parts = unzipSync(bytes);
  parts[sheetPath] = strToU8(strFromU8(parts[sheetPath]).replace('</worksheet>', ''));
  await assert.rejects(book.xlsx.load(zipSync(parts), { maxRows: 3 }), {
    message: 'Max row count (3) exceeded',
  });
  for (const options of [{ maxRows: 12, maxCols: 16 }, { maxRows: 0 }, { maxCols: undefined }])
    assert.equal((await new Workbook().xlsx.load(bytes, options)).getWorksheet().rowCount, 12);
  for (const options of [{ maxRows: -1 }, { maxCols: '3' }])
    await assert.rejects(book.xlsx.load(bytes, options), RangeError);
});
