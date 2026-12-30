import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, Zip, ZipDeflate, ZipPassThrough, zipSync } from 'fflate';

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

test('sizes beyond the limits of Excel read as the nearest one it allows', async () => {
  const sheet =
    (inner) =>
    ({ change }) => {
      change(sheetPath, /<sheetViews>.*<\/sheetViews>|(?=<sheetFormatPr)/, inner.views ?? '');
      change(
        sheetPath,
        /<sheetFormatPr[^>]*>/,
        '<sheetFormatPr defaultColWidth="300"/>' + inner.cols,
      );
      change('xl/styles.xml', /<sz val="11"\/>/, `<sz val="${inner.size}"/>`);
    };
  const view = (zoom) =>
    `<sheetViews><sheetView showGridLines="0" zoomScale="${zoom}" workbookViewId="0"/></sheetViews>`;
  for (const [zoom, scale] of [
    [500, 400],
    [5, 10],
    ['85.5', 85],
    [0, 100],
    ['x', 100],
  ]) {
    const cols = '<cols><col min="8" max="8" width="300"/><col min="9" max="9" width="-1"/></cols>';
    const book = await accepts(sheet({ views: view(zoom), cols, size: 500 }));
    const data = book.getWorksheet('Data');
    assert.equal(data.views[0].zoomScale, scale);
    assert.equal(data.views[0].showGridLines, false);
    assert.equal(data.properties.defaultColWidth, 255);
    assert.equal(data.getColumn(8).width, 255);
    assert.equal(data.getColumn(9).width, undefined);
    assert.equal(data.getCell('B2').font.size, 409);
  }
});

test('one leading slash in an entry name is dropped, and the other name checks still apply', async () => {
  const rename = (names) => (path) => (names.test(path) ? '/' + path : path);
  const zipped = async (name) =>
    zipSync(
      Object.fromEntries(
        Object.entries(unzipSync(await pack())).map(([path, bytes]) => [name(path), bytes]),
      ),
    );
  for (const names of [/./, /sheet1|rels|media/]) {
    const bytes = await zipped(rename(names));
    check(await new Workbook().xlsx.load(bytes));
    assert.equal((await rows(bytes)).length, 4);
  }
  const parts = unzipSync(await pack());
  for (const bytes of [
    await zipped((path) => '//' + path),
    await zipped((path) => '/../' + path),
    zipSync({ ...parts, ['/' + sheetPath]: parts[sheetPath] }),
    zipSync({ ...parts, ['/' + sheetPath.toUpperCase()]: parts[sheetPath] }),
  ]) {
    await assert.rejects(new Workbook().xlsx.load(bytes), { code: 'ARCHIVE' });
    await assert.rejects(rows(bytes), { code: 'ARCHIVE' });
  }
});

test('empty and malformed document properties leave the defaults', async () => {
  for (const name of ['docProps/core.xml', 'docProps/app.xml'])
    for (const text of ['', ' ', '<cp:coreProperties', '<!DOCTYPE a [<!ENTITY b "c">]><a>&b;</a>'])
      await accepts(({ add }) => add(name, text));
  const bytes = await pack(({ add }) => add('docProps/core.xml', '<a>'.repeat(100)));
  await assert.rejects(new Workbook().xlsx.load(bytes), { limit: 'maxDepth' });
});

// The offsets of the local header, the data descriptor and the directory record.
function records(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  const found = [];
  let at = view.getUint32(bytes.length - 6, true);
  while (view.getUint32(at, true) === 0x02014b50) {
    const [name, extra, comment] = [28, 30, 32].map((field) => view.getUint16(at + field, true));
    const local = view.getUint32(at + 42, true);
    const data = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
    const path = strFromU8(bytes.subarray(at + 46, at + 46 + name));
    found.push({ path, listed: at, local, data, end: data + view.getUint32(at + 20, true) });
    at += 46 + name + extra + comment;
  }
  return found;
}

test('a directory without the descriptor flag of its entries opens if nothing else differs', async () => {
  const parts = { ...unzipSync(await pack()), 'custom/empty.bin': new Uint8Array() };
  for (const Entry of [ZipDeflate, ZipPassThrough]) {
    const chunks = [];
    const zip = new Zip((error, chunk) => {
      assert.ifError(error);
      chunks.push(chunk);
    });
    for (const [name, bytes] of Object.entries(parts)) {
      const entry = new Entry(name);
      zip.add(entry);
      entry.push(bytes.subarray(0, 9));
      entry.push(bytes.subarray(9), true);
    }
    zip.end();
    const bytes = Buffer.concat(chunks);
    check(await new Workbook().xlsx.load(bytes));
    assert.equal((await rows(bytes)).length, 4);

    const found = records(bytes);
    for (const path of [sheetPath, 'custom/empty.bin']) {
      const { listed, local, data, end } = found.find((record) => record.path === path);
      // fflate writes no signature or a signature before the checksum.
      const descriptor = bytes.readUInt32LE(end) === 0x08074b50 ? end + 4 : end;
      assert.equal(bytes.readUInt16LE(local + 6) & 8, 8);
      assert.equal(bytes.readUInt16LE(listed + 8) & 8, 0);
      for (const [name, offset, bits] of [
        ['encryption flag', local + 6, 1],
        ['UTF-8 flag', local + 7, 8],
        ['compression method', local + 8, 8],
        ['file name', local + 30, 1],
        ['checksum in the descriptor', descriptor, 1],
        ['compressed size in the descriptor', descriptor + 4, 1],
        ['size in the descriptor', descriptor + 8, 1],
        ['checksum in the directory', listed + 16, 1],
        ['size in the directory', listed + 24, 1],
        ['encryption flag of the directory', listed + 8, 1],
        ...(end > data ? [['data', data + 40, 1]] : []),
      ]) {
        const changed = Buffer.from(bytes);
        changed[offset] ^= bits;
        await assert.rejects(
          new Workbook().xlsx.load(changed),
          (error) => ['ARCHIVE', 'UNSUPPORTED'].includes(error.code),
          name,
        );
      }
      // The opposite difference leaves no descriptor to compare.
      const opposite = Buffer.from(bytes);
      opposite[local + 6] ^= 8;
      opposite[listed + 8] ^= 8;
      await assert.rejects(new Workbook().xlsx.load(opposite), { code: 'ARCHIVE' });
    }
    const overlapping = Buffer.from(bytes);
    overlapping.writeUInt32LE(found[0].local, found[1].listed + 42);
    await assert.rejects(new Workbook().xlsx.load(overlapping), { code: 'ARCHIVE' });
  }
});

test('a what-if data table keeps the value it computed', async () => {
  const bytes = await pack(({ change }) =>
    change(sheetPath, '<v>2</v>', '<f t="dataTable" ref="B2:B4" r1="C1"/><v>2</v>'),
  );
  check(await new Workbook().xlsx.load(bytes));
});

test('missing strings, malformed style indexes and cells outside their row stay errors', async () => {
  const book = new Workbook();
  const keep = book.addWorksheet('Keep');
  for (const [from, to] of [
    ['<v>0</v>', '<v>9999</v>'],
    [/ s="\d+"/, ' s="x"'],
    ['r="B1"', 'r="B2"'],
    ['r="B1"', 'r="1B"'],
    ['r="B1"', 'r="XFE1"'],
    ['<row r="1"', '<row r="0"'],
    ['<row r="3"', '<row r="1048577"'],
    ['</sheetData>', '</sheetData><mergeCells><mergeCell ref="A5:XFE5"/></mergeCells>'],
    ['</sheetData>', '</sheetData><mergeCells><mergeCell ref="A0:B5"/></mergeCells>'],
  ]) {
    const bytes = await pack(({ change }) => change(sheetPath, from, to));
    await assert.rejects(book.xlsx.load(bytes), { code: 'DATA' }, String(to));
  }
  // Without any style records every format and date would be lost.
  const bare = await pack(({ parts }) => delete parts['xl/styles.xml']);
  await assert.rejects(book.xlsx.load(bare), { code: 'DATA' });
  await assert.rejects(rows(bare, { styles: 'cache' }), { code: 'DATA' });
  assert.equal(book.getWorksheet(), keep);
});

// Styles 1 and 2 are a date and an ordinary number format.
async function grid(rows) {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A1').value = new Date(0);
  sheet.getCell('A1').numFmt = 'yyyy-mm-dd';
  sheet.getCell('A2').numFmt = '0.00';
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(parts[sheetPath]);
  parts[sheetPath] = strToU8(
    xml.replace(/<dimension[^>]*>/, '').replace(/<sheetData>.*<\/sheetData>/s, () => rows),
  );
  return zipSync(parts);
}
const record = (n, ...cells) => `<row r="${n}">${cells.join('')}</row>`;
const data = (...rows) => `<sheetData>${rows.join('')}</sheetData>`;

function values(rows) {
  const result = {};
  for (const row of rows)
    row.eachCell({ includeEmpty: true }, (cell) => {
      if (cell.value === null && !cell.numFmt) return;
      result[cell.address] = [cell.value, cell.formula, cell.numFmt].slice(
        0,
        cell.numFmt ? 3 : cell.formula === undefined ? 1 : 2,
      );
    });
  return result;
}

// Read one grid in every reader, then in both package readers after a save.
// A document load can widen a shared range that a streaming read has already emitted.
async function reads(xml, expected, loaded = expected) {
  const load = async (bytes) => (await new Workbook().xlsx.load(bytes)).getWorksheet();
  const events = async (bytes) => {
    const rows = [];
    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles: 'cache' });
    for await (const sheet of reader) for await (const row of sheet) rows.push(row);
    return rows;
  };
  const bytes = await grid(xml);
  const owner = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles: 'cache' });
  await owner.read();
  const direct = new stream.xlsx.WorksheetReader({
    workbook: owner,
    id: 1,
    entry: Readable.from([unzipSync(bytes)[sheetPath]]),
    options: {},
  });
  const rows = [];
  for await (const row of direct) rows.push(row);
  assert.deepEqual(values(rows), expected);
  assert.deepEqual(values(await events(bytes)), expected);
  const sheet = await load(bytes);
  const all = (sheet) => sheet.getRows(1, sheet.rowCount) ?? [];
  assert.deepEqual(values(all(sheet)), loaded);
  const saved = await sheet.workbook.xlsx.writeBuffer();
  assert.deepEqual(values(all(await load(saved))), loaded);
  assert.deepEqual(values(await events(saved)), loaded);
  return strFromU8(unzipSync(saved)[sheetPath]);
}

test('one leading equals sign in a formula is dropped', async () => {
  await reads(
    data(
      record(
        1,
        '<c r="A1"><f>=SUM(A2:A3)</f><v>4</v></c>',
        '<c r="B1"><f t="array" ref="B1:B2">=A2:A3</f><v>4</v></c>',
        '<c r="C1"><f t="shared" ref="C1:C2" si="0">=A1</f><v>4</v></c>',
        '<c r="D1"><f> = A1</f><v>4</v></c>',
      ),
      record(2, '<c r="C2"><f t="shared" si="0"/><v>5</v></c>'),
    ),
    {
      A1: [{ formula: 'SUM(A2:A3)', result: 4 }, 'SUM(A2:A3)'],
      B1: [{ formula: 'A2:A3', shareType: 'array', ref: 'B1:B2', result: 4 }, 'A2:A3'],
      C1: [{ formula: 'A1', shareType: 'shared', ref: 'C1:C2', result: 4 }, 'A1'],
      D1: [{ formula: ' A1', result: 4 }, ' A1'],
      C2: [{ sharedFormula: 'C1', result: 5 }, 'A2'],
    },
  );
});

test('a formula record without an expression keeps the cached value', async () => {
  await reads(
    data(
      record(
        1,
        '<c r="A1"><f/><v>4</v></c>',
        '<c r="B1" t="str"><f>=</f><v>x</v></c>',
        '<c r="C1"><f t="array" ref="C1:C2"/><v>5</v></c>',
        '<c r="D1"><f t="shared" ref="D1:D2" si="4"/><v>6</v></c>',
        '<c r="E1"><f/></c>',
      ),
    ),
    { A1: [4], B1: ['x'], C1: [5], D1: [6] },
  );
});

test('numbers that Excel cannot hold are blank and keep formulas and formats', async () => {
  for (const text of ['NaN', 'Infinity', '-Infinity', '1e999', 'abc', '12abc'])
    await reads(
      data(
        record(
          1,
          `<c r="A1"><v>${text}</v></c>`,
          `<c r="B1" s="1"><v>${text}</v></c>`,
          `<c r="C1" s="2"><v>${text}</v></c>`,
          `<c r="D1"><f>1/0</f><v>${text}</v></c>`,
          `<c r="E1" s="1"><f>1/0</f><v>${text}</v></c>`,
          '<c r="F1"><v> 5 </v></c>',
        ),
      ),
      {
        B1: [null, undefined, 'yyyy-mm-dd'],
        C1: [null, undefined, '0.00'],
        D1: [{ formula: '1/0' }, '1/0'],
        E1: [{ formula: '1/0' }, '1/0', 'yyyy-mm-dd'],
        F1: [5],
      },
    );
});

test('a serial beyond the range of a Date stays a number with its date format', async () => {
  await reads(
    data(
      record(
        1,
        '<c r="A1" s="1"><v>2958465</v></c>',
        '<c r="B1" s="1"><v>2958466</v></c>',
        '<c r="C1" s="1"><v>1e15</v></c>',
        '<c r="D1" s="1"><f>9^9</f><v>387420489</v></c>',
      ),
    ),
    {
      A1: [new Date(Date.UTC(9999, 11, 31)), undefined, 'yyyy-mm-dd'],
      B1: [new Date(Date.UTC(10000, 0, 1)), undefined, 'yyyy-mm-dd'],
      C1: [1e15, undefined, 'yyyy-mm-dd'],
      D1: [{ formula: '9^9', result: 387420489 }, '9^9', 'yyyy-mm-dd'],
    },
  );
});

test('an error cell with other text reads as that text', async () => {
  await reads(
    data(
      record(
        1,
        '<c r="A1" t="e"><v>BAD</v></c>',
        '<c r="B1" t="e"><f>X()</f><v>Err:502</v></c>',
        '<c r="C1" t="e"><v>#BAD</v></c>',
        '<c r="D1" t="e"><v>_x0041_ &lt;</v></c>',
      ),
    ),
    {
      A1: ['BAD'],
      B1: [{ formula: 'X()', result: 'Err:502' }, 'X()'],
      C1: [{ error: '#BAD' }],
      D1: ['A <'],
    },
  );
});

const master = (address, ref, text, si = 0) =>
  `<c r="${address}"><f t="shared"${ref ? ` ref="${ref}"` : ''} si="${si}">${text}</f><v>1</v></c>`;
const follower = (address, si = 0) => `<c r="${address}"><f t="shared" si="${si}"/><v>2</v></c>`;
const start = (formula, ref) => [{ formula, shareType: 'shared', ref, result: 1 }, formula];
const linked = (address, formula) => [{ sharedFormula: address, result: 2 }, formula];
const alone = (formula, result = 2) => [{ formula, result }, formula];

test('followers outside the range of a shared formula keep their expression', async () => {
  // ExcelJS inserted a row inside C2:C4 and left the range as it was.
  const xml = await reads(
    data(
      record(2, master('C2', 'C2:C4', 'A2+$B$1')),
      record(3, follower('C3')),
      record(5, follower('B5'), follower('C5'), follower('D5')),
    ),
    {
      C2: start('A2+$B$1', 'C2:C4'),
      C3: linked('C2', 'A3+$B$1'),
      B5: alone('#REF!+$B$1'),
      C5: alone('A5+$B$1'),
      D5: alone('B5+$B$1'),
    },
    {
      C2: start('A2+$B$1', 'C2:D5'),
      C3: linked('C2', 'A3+$B$1'),
      B5: alone('#REF!+$B$1'),
      C5: linked('C2', 'A5+$B$1'),
      D5: linked('C2', 'B5+$B$1'),
    },
  );
  assert.match(xml, /<c r="C5"><f t="shared" si="0"\/>/);
});

test('a shared range that starts elsewhere moves to its master', async () => {
  // ExcelJS inserted a row above C2:C4. The master moved without its range.
  await reads(
    data(
      record(3, master('C3', 'C2:C4', 'A3')),
      record(4, follower('C4')),
      record(5, follower('C5')),
      record(6, follower('C6')),
    ),
    {
      C3: start('A3', 'C3:C5'),
      C4: linked('C3', 'A4'),
      C5: linked('C3', 'A5'),
      C6: alone('A6'),
    },
    {
      C3: start('A3', 'C3:C6'),
      C4: linked('C3', 'A4'),
      C5: linked('C3', 'A5'),
      C6: linked('C3', 'A6'),
    },
  );
  await reads(
    data(record(9, master('C9', 'A1:B2', 'A9'), follower('D9'), follower('E9'))),
    { C9: start('A9', 'C9:D10'), D9: linked('C9', 'B9'), E9: alone('C9') },
    { C9: start('A9', 'C9:E10'), D9: linked('C9', 'B9'), E9: linked('C9', 'C9') },
  );
  await reads(data(record(1, master('XFC1', 'A1:E1', 'A1'), follower('XFD1'))), {
    XFC1: start('A1', 'XFC1:XFD1'),
    XFD1: linked('XFC1', 'B1'),
  });
});

test('a shared formula without a usable range still translates its followers', async () => {
  await reads(
    data(record(1, master('D1', 'nowhere', 'B1', 'x')), record(2, follower('D2', 'x'))),
    { D1: start('B1', 'D1:D1'), D2: alone('B2') },
    { D1: start('B1', 'D1:D2'), D2: linked('D1', 'B2') },
  );
  // Without any range the first formula stays ordinary until the file is saved.
  const bytes = await grid(data(record(1, master('C1', '', 'A1')), record(2, follower('C2'))));
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]));
  const rows = [];
  for await (const sheet of reader) for await (const row of sheet) rows.push(row);
  assert.deepEqual(values(rows), { C1: alone('A1', 1), C2: alone('A2') });
  const book = await new Workbook().xlsx.load(bytes);
  const all = (book) => values(book.getWorksheet().getRows(1, 2));
  assert.deepEqual(all(book), { C1: alone('A1', 1), C2: linked('C1', 'A2') });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(all(copy), { C1: start('A1', 'C1:C2'), C2: linked('C1', 'A2') });
});

test('a shared follower without an earlier master keeps its value', async () => {
  await reads(
    data(
      record(1, follower('C1')),
      record(2, master('C2', 'C1:C3', 'A2')),
      record(3, follower('C3'), follower('D3', 8)),
    ),
    { C1: [2], C2: start('A2', 'C2:C4'), C3: linked('C2', 'A3'), D3: [2] },
  );
});

test('the latest of two shared masters with one index owns the followers after it', async () => {
  const xml = await reads(
    data(
      record(1, master('C1', 'C1:C2', 'A1')),
      record(2, follower('C2')),
      record(3, master('C3', 'C3:C4', 'A3*2')),
      record(4, follower('C4'), master('D4', '', 'A9')),
      record(5, follower('C5')),
    ),
    {
      C1: start('A1', 'C1:C2'),
      C2: linked('C1', 'A2'),
      C3: start('A3*2', 'C3:C4'),
      C4: linked('C3', 'A4*2'),
      // An expression without a range belongs to its own cell.
      D4: alone('A9', 1),
      C5: alone('A5*2'),
    },
    {
      C1: start('A1', 'C1:C2'),
      C2: linked('C1', 'A2'),
      C3: start('A3*2', 'C3:C5'),
      C4: linked('C3', 'A4*2'),
      D4: alone('A9', 1),
      C5: linked('C3', 'A5*2'),
    },
  );
  assert.deepEqual(
    xml.match(/si="\d+"/g),
    [0, 0, 1, 1, 1].map((n) => `si="${n}"`),
  );
});

test('translated shared formulas count against the text budget', async () => {
  const text = 'A1' + '+1'.repeat(500);
  const rows = [record(1, master('C1', 'C1:C1', text))];
  for (let n = 2; n <= 50; n++) rows.push(record(n, follower('B' + n)));
  const bytes = await grid(data(...rows));
  const limits = { maxText: 40_000 };
  await assert.rejects(new Workbook().xlsx.load(bytes, { limits }), {
    code: 'LIMIT',
    limit: 'maxText',
  });
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { limits });
  await assert.rejects(
    async () => {
      for await (const sheet of reader) for await (const _ of sheet);
    },
    { code: 'LIMIT', limit: 'maxText' },
  );
  await new Workbook().xlsx.load(bytes);
});

test('array formulas start at their cell, with one cell when there is no range', async () => {
  const array = (address, ref) =>
    `<c r="${address}"><f t="array"${ref} si="3">A1:A3</f><v>1</v></c>`;
  const expected = (ref) => [{ formula: 'A1:A3', shareType: 'array', ref, result: 1 }, 'A1:A3'];
  await reads(data(record(2, array('C2', ''), array('D2', ' ref="D1:D3"'))), {
    C2: expected('C2'),
    D2: expected('D2:D4'),
  });
});

test('an unknown formula kind reads as an ordinary formula', async () => {
  await reads(data(record(1, '<c r="A1"><f t="future" ref="A1:B1">B1</f><v>1</v></c>')), {
    A1: alone('B1', 1),
  });
});

test('an unknown cell type reads as a number or fails', async () => {
  const cell = (text) => data(record(1, `<c r="A1" t="future"><v>${text}</v></c>`));
  await reads(cell('5'), { A1: [5] });
  await assert.rejects(new Workbook().xlsx.load(await grid(cell('five'))), { code: 'UNSUPPORTED' });
});

test('a style index without a record leaves the cell and row unstyled', async () => {
  await reads(data('<row r="1" s="99" customFormat="1"><c r="A1" s="98"><v>1</v></c></row>'), {
    A1: [1],
  });
});

test('text beyond the cell size names the limit', async () => {
  const text = 'x'.repeat(32_768);
  const expected = { code: 'LIMIT', message: 'Cell text exceeds 32,767 characters' };
  const book = new Workbook();
  const keep = book.addWorksheet('Keep');
  for (const cell of [
    `<c r="A1" t="str"><v>${text}</v></c>`,
    `<c r="A1" t="e"><v>${text}</v></c>`,
    `<c r="A1" t="str"><f>B1</f><v>${text}</v></c>`,
    `<c r="A1" t="inlineStr"><is><t>${text}</t></is></c>`,
    `<c r="A1" t="inlineStr"><is><r><t>x</t></r><r><t>${text.slice(1)}</t></r></is></c>`,
  ]) {
    const bytes = await grid(data(record(1, cell)));
    await assert.rejects(book.xlsx.load(bytes), expected);
    await assert.rejects(rows(bytes), expected);
  }
  const shared = await pack(({ change }) => change('xl/sharedStrings.xml', '>Name<', `>${text}<`));
  await assert.rejects(book.xlsx.load(shared), expected);
  await assert.rejects(rows(shared), expected);
  const formula = await grid(data(record(1, `<c r="A1"><f>${'1+'.repeat(4096)}1</f></c>`)));
  await assert.rejects(book.xlsx.load(formula), {
    code: 'LIMIT',
    message: 'Formula exceeds 8,192 characters',
  });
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

test('hidden content below a merge keeps the shared formulas that start there', async () => {
  const cells = (ref) =>
    grid(
      data(
        record(
          1,
          '<c r="A1"><f>D1+1</f><v>1</v></c>' +
            `<c r="B1"><f t="shared" si="0" ref="${ref}">C1*2</f><v>2</v></c>`,
        ),
        record(2, '<c r="B2"><f t="shared" si="0"/><v>4</v></c>'),
        record(3, '<c r="B3"><f t="shared" si="0"/><v>6</v></c>'),
      ) + '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>',
    );
  const read = (sheet) => ['A1', 'B2', 'B3'].map((address) => sheet.getCell(address).formula);
  // The second range omits the followers.
  for (const ref of ['B1:B3', 'B1']) {
    const book = await new Workbook().xlsx.load(await cells(ref));
    assert.deepEqual(read(book.worksheets[0]), ['D1+1', 'C2*2', 'C3*2']);
    assert.equal(book.worksheets[0].getCell('B3').result, 6);
    const again = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.deepEqual(read(again.worksheets[0]), ['D1+1', 'C2*2', 'C3*2']);
  }
  // Each separated formula counts toward the text limit.
  const text = 'C1*2'.length + 'D1+1'.length + 'C2*2'.length;
  const book = new Workbook();
  const limits = { maxText: text };
  await assert.rejects(book.xlsx.load(await cells('B1:B3'), { limits }), { limit: 'maxText' });
});

test('a time without a date reads like the serial of that time', async () => {
  const bytes = await grid(
    data(
      record(1, '<c r="A1" t="d"><v>12:30:00</v></c>'),
      record(2, '<c r="A2" t="d"><v>06:00:00.250</v></c>'),
    ),
  );
  const expected = ['1899-12-30T12:30:00.000Z', '1899-12-30T06:00:00.250Z'];
  const book = await new Workbook().xlsx.load(bytes);
  const column = book.worksheets[0].getColumn(1).values.slice(1);
  assert.deepEqual(
    column.map((date) => date.toISOString()),
    expected,
  );
  assert.deepEqual(
    (await rows(bytes)).map(([, date]) => date.toISOString()),
    expected,
  );
  const again = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(again.worksheets[0].getCell('A1').value.toISOString(), expected[0]);
  for (const text of ['25:00:00', '12:61:00', '12:30'])
    await assert.rejects(
      new Workbook().xlsx.load(await grid(data(record(1, `<c r="A1" t="d"><v>${text}</v></c>`)))),
      { code: 'DATA' },
    );
});

test('rows and cells may come in any order', async () => {
  await reads(
    data(
      record(3, '<c r="C3"><v>9</v></c>', '<c r="A3" s="2"><v>7</v></c>', '<c><v>8</v></c>'),
      record(1, '<c r="B1"><v>2</v></c>', '<c r="A1"><v>1</v></c>'),
      // A record without a number follows the one before it, not the last row.
      '<row><c r="A2"><v>4</v></c></row>',
    ),
    { A1: [1], B1: [2], A2: [4], A3: [7, undefined, '0.00'], B3: [8], C3: [9] },
  );
  // The streaming reader keeps the order of the file, as in ExcelJS.
  const bytes = await grid(
    data(record(2, '<c r="A2"><v>2</v></c>'), record(1, '<c r="A1"><v>1</v></c>')),
  );
  assert.deepEqual(await rows(bytes), [
    ['sheet1', 2],
    ['sheet1', 1],
  ]);
  const { rowCount, columns } = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.deepEqual([rowCount, columns.length], [2, 1]);
});

test('the last of two records for a row or cell wins', async () => {
  const xml = data(
    '<row r="1" ht="30" hidden="1" outlineLevel="2" s="2"><c r="A1"><v>1</v></c><c r="D1"/></row>',
    record(2, '<c r="A2" s="2"><v>2</v></c>', '<c r="A2"><v>3</v></c>'),
    record(3, '<c r="A3" s="2"><v>4</v></c>', '<c r="A3"/>', '<c r="B3"><v>5</v></c>'),
    record(3, '<c r="A3" s="2"><v>4</v></c>', '<c r="A3"/>', '<c r="B3"/>', '<c r="B3" s="2"/>'),
    record(1, '<c r="B1"><v>6</v></c>'),
  );
  const bytes = await grid(xml);
  const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.deepEqual(values(sheet.getRows(1, 3)), {
    B1: [6],
    A2: [3],
    // An unstyled blank is no content. ExcelJS leaves the earlier cell alone.
    A3: [4, undefined, '0.00'],
    B3: [null, undefined, '0.00'],
  });
  const { height, hidden, outlineLevel, numFmt } = sheet.getRow(1);
  assert.deepEqual([height, hidden, outlineLevel, numFmt], [undefined, false, 0, undefined]);
  assert.equal(sheet.rowCount, 3);
  // Every record of a row reaches the caller of the streaming reader.
  for (const styles of ['cache', 'ignore']) {
    const seen = [];
    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles });
    for await (const sheet of reader)
      for await (const row of sheet) seen.push([row.number, row.height, row.values.slice(1)]);
    assert.deepEqual(seen, [
      [1, 30, [1]],
      [2, undefined, [3]],
      [3, undefined, [4, 5]],
      [3, undefined, [4]],
      [1, undefined, [, 6]],
    ]);
  }
  const limits = { maxRows: 4 };
  await assert.rejects(new Workbook().xlsx.load(bytes, { limits }), { limit: 'maxRows' });
  await assert.rejects(new Workbook().xlsx.load(bytes, { limits: { maxCells: 11 } }), {
    limit: 'maxCells',
  });
});

test('formulas keep their expression when a later record replaces their shared master', async () => {
  await reads(
    data(
      record(1, master('C1', 'C1:C3', 'A1'), follower('D1')),
      record(2, follower('C2')),
      // This row replaces the master. Its own group cannot use the same address.
      record(1, master('C1', 'C1:C3', 'B1*2', 1), follower('D1', 1)),
      record(3, follower('C3', 1), follower('D3')),
    ),
    {
      C1: alone('B1*2', 1),
      D1: alone('C1*2'),
      C2: linked('C1', 'A2'),
      C3: alone('B3*2'),
      D3: alone('B3'),
    },
    {
      C1: alone('B1*2', 1),
      D1: alone('C1*2'),
      C2: alone('A2'),
      C3: alone('B3*2'),
      D3: alone('B3'),
    },
  );
  await reads(
    data(
      record(1, master('C1', 'C1:D2', 'A1'), follower('D1'), '<c r="C1"><v>5</v></c>'),
      record(2, follower('D2'), follower('E2')),
    ),
    { C1: [5], D1: linked('C1', 'B1'), D2: alone('B2'), E2: alone('C2') },
    { C1: [5], D1: alone('B1'), D2: alone('B2'), E2: alone('C2') },
  );
});

test('many repeated records take time and memory in proportion to their number', async () => {
  const n = 40_000;
  const { columns } = new Workbook().addWorksheet().getCell('GU1').worksheet;
  const wide = columns.slice(3).map(({ letter }) => follower(letter + 1));
  const bytes = await grid(
    data(
      ...Array.from({ length: n }, (_, i) => record(i + 1, `<c r="A${i + 1}"><v>1</v></c>`)),
      ...Array.from({ length: n }, () => record(n, master('C' + n, 'C1:C' + n, 'A1'))),
      record(n + 1, master('C' + (n + 1), 'A1:XFD1048576', 'A1')),
      ...Array.from({ length: 200 }, () => record(1, master('C1', 'C1:XFD1048576', 'A1'), ...wide)),
    ),
  );
  const start = performance.now();
  const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(sheet.rowCount, n + 1);
  assert.equal(sheet.getCell('D1').formula, 'B1');
  // A second is ample. A scan of the sheet for each record takes minutes.
  assert.ok(performance.now() - start < 20_000);
});

test('columns may follow the data and the last of several lists wins', async () => {
  const cols = (n, width) => `<cols><col min="${n}" max="${n}" width="${width}"/></cols>`;
  const cells = data(record(1, '<c r="C1"><v>1</v></c>'));
  for (const [xml, widths] of [
    [cells + cols(1, 20), [20, undefined, undefined]],
    [cols(1, 20) + cols(2, 30) + cells, [undefined, 30, undefined]],
    [cols(1, 20) + cells + cols(2, 30), [undefined, 30, undefined]],
  ]) {
    const bytes = await grid(xml);
    const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.deepEqual(
      sheet.columns.map(({ width }) => width),
      widths,
    );
    for await (const sheet of new stream.xlsx.WorkbookReader(Readable.from([bytes]))) {
      for await (const row of sheet) assert.equal(row.getCell(3).value, 1);
      assert.deepEqual([sheet.getColumn(1).width, sheet.getColumn(2).width], widths.slice(0, 2));
    }
  }
});

test('sheet data may be missing, and the last of several sections wins', async () => {
  const first = data(record(1, '<c r="A1"><v>1</v></c>'), record(4, '<c r="D4"><v>4</v></c>'));
  const second = data(record(1, '<c r="B1"><v>2</v></c>'));
  for (const [xml, expected, columns, streamed] of [
    ['', {}, 0, []],
    [first + '<sheetData/>', {}, 0, [1, 4]],
    [first + second, { B1: [2] }, 2, [1, 4, 1]],
  ]) {
    const bytes = await grid(xml);
    const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.deepEqual(values(sheet.getRows(1, sheet.rowCount) ?? []), expected);
    assert.equal(sheet.columns.length, columns);
    const seen = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(Readable.from([bytes])))
      for await (const row of sheet) seen.push(row.number);
    assert.deepEqual(seen, streamed);
  }
});

test('inline text counts beside a formula, in another type and without its element', async () => {
  const cell = (address, attrs, xml) => `<c r="${address}"${attrs}>${xml}</c>`;
  const inline = ' t="inlineStr"';
  const text = '<is><t>ab</t></is>';
  const runs = '<is><r><t>a</t></r><r><rPr><b/></rPr><t>b</t></r></is>';
  await reads(
    data(
      record(
        1,
        cell('A1', inline, '<f>B1</f>' + text),
        cell('B1', inline, '<f>C1</f>' + runs),
        cell('C1', inline, '<f>D1</f><v>ab</v>'),
        cell('D1', ' t="str"', '<f>E1</f>' + text),
        cell('E1', ' t="str"', text),
        cell('F1', inline, '<v>5</v>'),
        cell('G1', inline, '<v>a_x005F_x0009_</v>'),
        cell('H1', ' t="str"', '<is><t>a_x005F_x0009_</t></is>'),
        cell('I1', '', '<is><t>12</t></is>'),
        cell('J1', ' t="b"', '<is><t>1</t></is>'),
        // Text in a numeric cell reads as blank, wherever it is.
        cell('K1', '', text),
        cell('L1', inline, '<v/>'),
        cell('M1', inline, '<v>5</v>' + text),
      ),
    ),
    {
      A1: alone('B1', 'ab'),
      B1: alone('C1', 'ab'),
      C1: alone('D1', 'ab'),
      D1: alone('E1', 'ab'),
      E1: ['ab'],
      F1: ['5'],
      G1: ['a_x0009_'],
      H1: ['a_x0009_'],
      I1: [12],
      J1: [true],
      M1: ['ab'],
    },
  );
});

test('a merge reference that is not a cell range is skipped', async () => {
  const refs = ['#REF!', 'A:B', '1:2', '', 'A1:B', 'A1:B2:C3', 'A1 B2', 'Sheet1!A1:B1', 'A1:B2'];
  const merges = refs.map((ref) => `<mergeCell ref="${ref}"/>`).join('');
  const bytes = await grid(
    data(record(1, '<c r="A1"><v>1</v></c>')) + `<mergeCells>${merges}</mergeCells>`,
  );
  const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.deepEqual(sheet.model.merges, ['A1:B2']);
});
