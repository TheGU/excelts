import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const office = 'http://schemas.openxmlformats.org/';
const iso = 'http://purl.oclc.org/ooxml/';
const main = [office + 'spreadsheetml/2006/main', iso + 'spreadsheetml/main'];
const rels = [office + 'officeDocument/2006/relationships', iso + 'officeDocument/relationships'];
// The Strict names of ISO/IEC 29500-1. Parts of the package itself keep theirs.
const names = [
  main,
  rels,
  [office + 'drawingml/2006/main', iso + 'drawingml/main'],
  [office + 'drawingml/2006/spreadsheetDrawing', iso + 'drawingml/spreadsheetDrawing'],
  [office + 'officeDocument/2006/extended-properties', iso + 'officeDocument/extended-properties'],
  [office + 'officeDocument/2006/docPropsVTypes', iso + 'officeDocument/docPropsVTypes'],
];
const png = Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10]);

async function source(edit = () => {}) {
  const book = new Workbook();
  Object.assign(book, { creator: 'Ada', company: 'Tide', manager: 'Lin' });
  const sheet = book.addWorksheet('Data', { views: [{ state: 'frozen', ySplit: 1 }] });
  sheet.addRow(['Name', 'Day', { richText: [{ text: 'Rich', font: { bold: true } }] }]);
  sheet.addRow(['Pen', new Date('2024-02-09T00:00:00Z'), 2.5]);
  sheet.getCell('B2').numFmt = 'dd/mm/yyyy';
  sheet.getCell('C2').style = {
    numFmt: '0.000',
    font: { color: { theme: 4 }, name: 'Arial', size: 9 },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFCC00' } },
    border: { top: { style: 'thin' } },
    alignment: { wrapText: true },
  };
  sheet.getColumn(2).width = 21;
  sheet.getCell('A3').value = { text: 'Site', hyperlink: 'https://example.org/' };
  sheet.getCell('B3').value = { formula: 'C2*2', result: 5 };
  sheet.getCell('A1').note = { texts: [{ text: 'Check' }], editAs: 'oneCells' };
  sheet.addTable({ name: 'Items', ref: 'E1', columns: [{ name: 'Item' }], rows: [['Ink']] });
  const image = book.addImage({ extension: 'png', buffer: png });
  sheet.addImage(image, {
    tl: { col: 6, row: 1 },
    ext: { width: 40, height: 30 },
    hyperlinks: { hyperlink: 'https://example.org/p', tooltip: 'Go' },
  });
  sheet.addBackgroundImage(image);
  sheet.mergeCells('A5:B6');
  sheet.getCell('C3').dataValidation = { type: 'list', formulae: ['"a,b"'] };
  sheet.addConditionalFormatting({
    ref: 'C1:C3',
    rules: [
      { type: 'expression', formulae: ['C1>1'], style: { font: { italic: true } } },
      { type: 'dataBar', cfvo: [{ type: 'min' }, { type: 'max' }], color: { argb: 'FF00FF00' } },
    ],
  });
  book.definedNames.add('Data!$C$2', 'Price');
  book.addWorksheet('Hidden', { state: 'hidden' }).getCell('A1').value = 'Last';
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const change = (name, from, to) => {
    const xml = strFromU8(parts[name]);
    assert.ok(xml.includes(from), name);
    parts[name] = strToU8(xml.replace(from, () => to));
    return xml;
  };
  change('xl/theme/theme1.xml', '<a:clrScheme name="Office"', '<a:clrScheme name="50%"');
  edit(change);
  return parts;
}

function rename(parts, pairs, select = () => true) {
  return Object.fromEntries(
    Object.entries(parts).map(([name, bytes]) => {
      if (!/\.(?:xml|rels)$/.test(name) || !select(name)) return [name, bytes];
      let xml = strFromU8(bytes);
      for (const [from, to] of pairs) xml = xml.replaceAll(from, to);
      return [name, strToU8(xml)];
    }),
  );
}
const strict = (parts) => {
  const result = rename(parts, names);
  const edit = (path, from, to) => {
    const xml = strFromU8(result[path]);
    assert.match(xml, from, path);
    result[path] = strToU8(xml.replace(from, to));
  };
  edit('xl/workbook.xml', /<workbook /, '<workbook conformance="strict" ');
  edit(
    'xl/theme/theme1.xml',
    /(<a:(?:lumMod|satMod|tint|shade|alpha|gs) (?:val|pos)=")(\d+)"/g,
    (_, start, value) => `${start}${value / 1000}%"`,
  );
  return result;
};
const load = (parts) => new Workbook().xlsx.load(zipSync(parts));

async function events(parts) {
  const reader = new stream.xlsx.WorkbookReader(Readable.from([Buffer.from(zipSync(parts))]), {
    worksheets: 'emit',
    sharedStrings: 'cache',
    styles: 'cache',
    hyperlinks: 'cache',
  });
  const result = [];
  for await (const sheet of reader) {
    for await (const row of sheet)
      row.eachCell((cell) => result.push([sheet.name, cell.address, cell.value, cell.style]));
    result.push([sheet.name, sheet.state, sheet.hyperlinks]);
  }
  return { reader, result };
}

test('a Strict workbook reads like the Transitional one and is saved as Transitional', async () => {
  const parts = await source();
  const expected = await load(parts);
  const book = await load(strict(parts));
  assert.deepEqual(book.model, expected.model);
  const sheet = book.getWorksheet('Data');
  assert.equal(book.company, 'Tide');
  assert.ok(book.model.themes.theme1);
  assert.equal(sheet.getCell('A1').note.texts[0].text, 'Check');
  assert.equal(sheet.getTable('Items').ref, 'E1');
  assert.equal(sheet.getImages()[0].range.hyperlinks.tooltip, 'Go');
  assert.equal(sheet.getCell('C2').font.color.theme, 4);
  assert.match(book.model.themes.theme1, /<a:satMod val="\d+"\/>/);
  assert.match(book.model.themes.theme1, /<a:clrScheme name="50%"/);

  const saved = unzipSync(await book.xlsx.writeBuffer());
  for (const [name, bytes] of Object.entries(saved))
    if (!name.endsWith('.png')) assert.ok(!strFromU8(bytes).includes('purl.oclc.org'), name);
  assert.deepEqual((await load(saved)).model, expected.model);
});

test('the streaming reader accepts a Strict workbook', async () => {
  const parts = await source();
  const { result } = await events(strict(parts));
  assert.deepEqual(result, (await events(parts)).result);
  assert.ok(result.length > 8);
});

test('appended Strict styles keep the namespace of their stylesheet', async () => {
  const parts = await source();
  parts['xl/styles.xml'] = strToU8(
    strFromU8(parts['xl/styles.xml']).replace(/<dxfs.*<\/dxfs>/, (xml) => xml + ' '),
  );
  const files = strict(parts);
  const { reader } = await events(files);
  const id = reader.styles.addDxfStyle({ numFmt: '0.0000"x"', font: { strike: true } });
  const xml = reader.styles.xml;
  assert.ok(!xml.includes(main[0]));
  files['xl/styles.xml'] = strToU8(xml);
  const again = await events(files);
  assert.equal(again.reader.styles.getDxfStyle(id).numFmt.formatCode, '0.0000"x"');
});

test('ISO 8601 date cells load as dates with their format', async () => {
  // Excel writes elapsed times as durations. The last two are the dates that
  // their serials have in a Transitional file.
  const cells = [
    ['2024-02-09', '2024-02-09T00:00:00.000Z'],
    ['2024-02-09T13:45:30.500', '2024-02-09T13:45:30.500Z'],
    ['13:45:30', '1899-12-30T13:45:30.000Z'],
    ['PT0.5S', '1899-12-30T00:00:00.500Z'],
    ['PT36H15M30S', '1900-01-01T12:15:30.000Z'],
  ];
  const path = 'xl/worksheets/sheet1.xml';
  const parts = await source((change) => {
    const [date, id] = /<c r="B2" s="(\d+)"><v>45331<\/v><\/c>/.exec(change(path, '', ''));
    change(path, date, date.replace('45331', cells[0][0]).replace('<c ', '<c t="d" '));
    const rows = cells.map(
      ([text], n) =>
        `<row r="${n + 10}"><c r="B${n + 10}" s="${id}" t="d"><v>${text}</v></c></row>`,
    );
    change(path, '</sheetData>', rows.join('') + '</sheetData>');
  });
  const book = await load(strict(parts));
  const saved = await load(unzipSync(await book.xlsx.writeBuffer()));
  const { result } = await events(strict(parts));
  const streamed = new Map(result.map(([, address, value, style]) => [address, { value, style }]));
  for (const [address, iso] of [
    ['B2', cells[0][1]],
    ...cells.map(([, iso], n) => ['B' + (n + 10), iso]),
  ])
    for (const { value, style } of [
      book.getWorksheet('Data').getCell(address),
      saved.getWorksheet('Data').getCell(address),
      streamed.get(address),
    ]) {
      assert.equal(value.toISOString(), iso, address);
      assert.equal(style.numFmt, 'dd/mm/yyyy', address);
    }
  for (const text of ['PT', 'P1D', 'PT1H ', '-PT1H', 'PT1.5H', 'PT1M1H'])
    await assert.rejects(
      load(
        await source((change) =>
          change(path, '<v>2.5</v></c>', `<v>2.5</v></c><c r="D2" t="d"><v>${text}</v></c>`),
        ),
      ),
      { code: 'DATA' },
      text,
    );
});

test('Strict and Transitional names mean the same wherever a file mixes them', async () => {
  const parts = await source();
  const expected = (await load(parts)).model;
  const files = Object.keys(parts).filter((name) => /\.(?:xml|rels)$/.test(name));
  const renamed = files.filter((name) => {
    const [before, after] = [parts, rename(parts, names, (path) => path === name)];
    return strFromU8(before[name]) !== strFromU8(after[name]);
  });
  // Strict names in the workbook relationships alone once lost every sheet.
  assert.ok(renamed.includes('xl/_rels/workbook.xml.rels'));
  // Every part with a compared name: package and part relationships, workbook,
  // styles, strings, theme, properties, sheets, drawing, notes and table.
  assert.ok(renamed.length >= 11, renamed.join());
  for (const name of renamed)
    assert.deepEqual(
      (await load(rename(parts, names, (path) => path === name))).model,
      expected,
      name,
    );
  // LibreOffice and the standard spell the application properties differently.
  const spelled = rename(parts, [
    [office + 'officeDocument/2006/extended-properties', iso + 'officeDocument/extendedProperties'],
    [rels[0] + '/extended-properties', rels[1] + '/extendedProperties'],
  ]);
  assert.deepEqual((await load(spelled)).model, expected);
  // Two spellings of one attribute stay a duplicate.
  const both = { ...parts, 'xl/workbook.xml': parts['xl/workbook.xml'] };
  both['xl/workbook.xml'] = strToU8(
    strFromU8(parts['xl/workbook.xml']).replace(
      '<sheet ',
      `<sheet xmlns:s="${rels[1]}" s:id="sheet2" `,
    ),
  );
  await assert.rejects(load(both), { code: 'XML' });
  await assert.rejects(events(both), { code: 'XML' });
});

test('unknown and look-alike names stay unknown', async () => {
  const parts = await source();
  const outcome = async (pairs, select) => {
    const files = rename(parts, pairs, select);
    const results = [];
    for (const read of [load, events])
      results.push(
        await read(files).then(
          () => 'read',
          ({ code }) => code,
        ),
      );
    return results;
  };
  const alike = ([, name]) => [
    name + '/',
    name.toUpperCase(),
    ' ' + name,
    name.replace('http:', 'https:'),
    name.replace('purl.oclc.org', 'purl.oclc.org.example.org'),
    name.replace('purl.oclc.org', 'purl.org'),
    name.replace(/\/(\w+)$/, '/2006/$1'),
    'urn:privateMarker',
  ];
  const [book, sheet] = ['xl/workbook.xml', 'xl/worksheets/sheet1.xml'];
  for (const name of alike(main))
    for (const part of [book, sheet])
      assert.deepEqual(
        await outcome([[main[0], name]], (path) => path === part),
        ['PACKAGE', 'PACKAGE'],
        name,
      );
  for (const name of alike(rels)) {
    assert.deepEqual(await outcome([[rels[0], name]], (path) => path === book), ['XML', 'XML']);
    // One unknown tab is skipped. Losing every worksheet that way is an error.
    const type = [rels[0] + '/worksheet"', name + '/worksheet"'];
    assert.deepEqual(await outcome([type]), ['PACKAGE', 'PACKAGE'], name);
    const one = rename(parts, [
      [type[0] + ' Target="worksheets/sheet2', type[1] + ' Target="worksheets/sheet2'],
    ]);
    assert.deepEqual(
      (await load(one)).worksheets.map((sheet) => sheet.name),
      ['Data'],
      name,
    );
    // Without their relationships the optional parts are absent.
    const kinds = ['drawing', 'comments', 'table', 'vmlDrawing', 'image'];
    const pairs = kinds.map((kind) => [`${rels[0]}/${kind}"`, `${name}/${kind}"`]);
    const plain = (await load(rename(parts, pairs))).getWorksheet('Data');
    assert.equal(plain.getCell('A1').note, undefined);
    assert.equal(plain.getImages().length, 0);
    assert.equal(plain.getTables().length, 0);
    assert.equal(plain.getCell('A2').value, 'Pen');
  }
  const cell = await load(
    rename(parts, [['<c r="C2"', `<x:c xmlns:x="${main[1]}/" r="C2"><x:v>9</x:v></x:c><c r="C2"`]]),
  );
  assert.equal(cell.getWorksheet('Data').getCell('C2').value, 2.5);
});

test('part readers accept Strict parts and records', async () => {
  const parts = strict(await source());
  const { xlsx } = new Workbook();
  const input = (name) => Readable.from([Buffer.from(parts[name])]);
  const book = await xlsx.parseWorkbook(input('xl/workbook.xml'));
  assert.deepEqual(
    book.sheets.map(({ name, state }) => [name, state]),
    [
      ['Data', undefined],
      ['Hidden', 'hidden'],
    ],
  );
  const strings = await xlsx.parseSharedStrings(input('xl/sharedStrings.xml'));
  assert.ok(strings.values.includes('Pen'));
  // The records stay as written.
  const workbookRels = await xlsx.parseRels(input('xl/_rels/workbook.xml.rels'));
  assert.ok(workbookRels.every(({ Type }) => Type.startsWith(rels[1] + '/')));
  const model = (type) => ({
    sheets: [{ id: 1, name: 'Data', rId: 'a' }],
    workbookRels: [
      { Id: 'a', Type: type, Target: 'worksheets/sheet1.xml' },
      { Id: 'b', Target: 'c' },
    ],
    worksheetHash: { 'xl/worksheets/sheet1.xml': { sheetNo: 1, rows: [] } },
    // A record without a type has no kind.
    worksheetRels: { 1: [{ Id: 'n', Target: '../comments1.xml' }] },
  });
  const known = model(rels[1] + '/worksheet');
  xlsx.reconcile(known);
  assert.equal(known.worksheets[0].name, 'Data');
  for (const type of [undefined, rels[1] + 'worksheet', rels[1] + '/worksheets', 'worksheet'])
    assert.throws(() => xlsx.reconcile(model(type)), { code: 'PACKAGE' });
});
