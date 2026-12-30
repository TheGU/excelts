import test from 'node:test';
import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const part = 'xl/styles.xml';
const text = (bytes, path) => strFromU8(unzipSync(bytes)[path]);
const palette = ['00000000', '00FFFFFF', '00FF0000', 'FF123456'];
const colors = (list = palette) =>
  `<colors><indexedColors>${list.map((rgb) => `<rgbColor rgb="${rgb}"/>`).join('')}</indexedColors><mruColors><color rgb="FF00FF00"/></mruColors></colors>`;
const table = (name, items) => `<${name} count="${items.length}">${items.join('')}</${name}>`;
const xf = (ids, rest = '', children = '') => {
  const [numFmt, font, fill, border, style] = ids;
  const attrs = `numFmtId="${numFmt}" fontId="${font}" fillId="${fill}" borderId="${border}"${style === undefined ? '' : ` xfId="${style}"`}${rest}`;
  return children ? `<xf ${attrs}>${children}</xf>` : `<xf ${attrs}/>`;
};
const solid = (argb) =>
  `<fill><patternFill patternType="solid"><fgColor rgb="${argb}"/></patternFill></fill>`;
const only = (...applied) =>
  ['NumberFormat', 'Font', 'Fill', 'Border', 'Alignment', 'Protection']
    .filter((name) => !applied.includes(name))
    .map((name) => ` apply${name}="0"`)
    .join('');

// The records are in the order in which a save writes them.
const tables = {
  fonts: [
    '<font><name val="Arial"/><sz val="10"/></font>',
    '<font><color rgb="FF006100"/><name val="Arial"/><sz val="10"/></font>',
    '<font><b val="1"/><name val="Arial"/><sz val="10"/></font>',
  ],
  fills: [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
    solid('FFC6EFCE'),
    solid('FFFFFF00'),
  ],
  borders: ['<border><left/><right/><top/><bottom/><diagonal/></border>'],
  cellStyleXfs: [
    xf([0, 0, 0, 0]),
    xf([0, 1, 2, 0], only('Font', 'Fill')),
    xf([44, 0, 0, 0], only('NumberFormat')),
    xf([9, 0, 0, 0], only('NumberFormat', 'Alignment'), '<alignment horizontal="right"/>'),
  ],
  cellXfs: [
    xf([0, 0, 0, 0, 0]),
    xf([0, 1, 2, 0, 1]),
    xf([0, 2, 2, 0, 1], ' applyFont="1"'),
    xf([44, 0, 0, 0, 2]),
    xf([9, 0, 3, 0, 3], ' applyFill="1"', '<alignment horizontal="right"/>'),
    xf([0, 0, 0, 0, 0], ' quotePrefix="1"'),
    xf([2, 0, 0, 0, 0], ' applyNumberFormat="1"'),
  ],
  cellStyles: [
    '<cellStyle name="Standard" xfId="0" builtinId="0"/>',
    '<cellStyle name="Good" xfId="1" builtinId="26" customBuiltin="1"/>',
    '<cellStyle name="Currency" xfId="2" builtinId="4"/>',
    '<cellStyle name="R&amp;D &quot;share&quot;" xfId="3" hidden="1"/>',
  ],
};
const stylesXml = (changes = {}, end = colors()) =>
  `<styleSheet xmlns="${spreadsheet}">${Object.entries({ ...tables, ...changes })
    .map(([name, items]) => table(name, items))
    .join('')}<dxfs count="0"/>${end}</styleSheet>`;

/** Row 1 uses every format, in order. */
async function file(xml = stylesXml(), formats = tables.cellXfs.length) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  for (let col = 1; col <= formats; col++) sheet.getCell(1, col).value = '=A' + col;
  const files = unzipSync(await book.xlsx.writeBuffer({ useSharedStrings: false }));
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(
    strFromU8(files[path]).replace(/<c r="([A-Z])1"/g, (match, letter) => {
      return `${match} s="${letter.charCodeAt(0) - 65}"`;
    }),
  );
  files[part] = strToU8(xml);
  return zipSync(files);
}
const load = async (bytes) => new Workbook().xlsx.load(bytes);
const save = async (book, options) => book.xlsx.writeBuffer(options);
const entries = (xml, name, entry) =>
  xml
    .match(new RegExp(`<${name} [^>]*>(.*?)</${name}>`, 's'))[1]
    .match(new RegExp(`<${entry} .*?(?:/>(?=<${entry} |$)|</${entry}>)`, 'gs'));
const formatOf = (bytes, address, sheet = 1) => {
  const cell = text(bytes, `xl/worksheets/sheet${sheet}.xml`).match(
    new RegExp(`<c r="${address}"(?: s="(\\d+)")?`),
  );
  return entries(text(bytes, part), 'cellXfs', 'xf')[Number(cell[1] ?? 0)];
};

test('named styles, the palette and quote prefixes survive a load and a save', async () => {
  const bytes = await file();
  const book = await load(bytes);
  const saved = await save(book);
  const xml = text(saved, part);
  for (const [name, entry] of [
    ['fonts', 'font'],
    ['fills', 'fill'],
    ['cellStyles', 'cellStyle'],
    ['cellXfs', 'xf'],
  ])
    if (entry !== 'font' && entry !== 'fill')
      assert.deepEqual(entries(xml, name, entry), tables[name], name);
  assert.deepEqual(entries(xml, 'cellStyleXfs', 'xf'), tables.cellStyleXfs);
  assert.equal(xml.match(/<font>/g).length, tables.fonts.length);
  assert.equal(xml.match(/<fill>/g).length, tables.fills.length);
  assert.ok(xml.indexOf('<colors>') > xml.indexOf('<dxfs'));
  assert.match(
    xml,
    /<indexedColors><rgbColor rgb="00000000"\/><rgbColor rgb="00FFFFFF"\/><rgbColor rgb="00FF0000"\/><rgbColor rgb="FF123456"\/><\/indexedColors>/,
  );
  const copy = new Workbook();
  copy.model = structuredClone(book.model);
  for (const other of [await load(saved), copy, book])
    assert.equal(text(await save(other), part), xml);
  // The fields of ExcelJS do not change.
  const cell = book.getWorksheet().getCell('B1');
  assert.deepEqual(Object.keys(cell.style), ['font', 'fill', 'border']);
  assert.equal(cell.model.style.cellStyle, 'Good');
  assert.equal(book.getWorksheet().getCell('F1').model.style.quotePrefix, true);
  assert.equal(book.getWorksheet().getCell('G1').model.style.cellStyle, undefined);
});

test('an ordinary workbook gets no named styles or palette', async () => {
  const book = new Workbook();
  book.addWorksheet('Data').getCell('A1').font = { bold: true };
  const loaded = await load(await save(book));
  for (const { model } of [book, loaded]) {
    assert.equal(model.cellStyles, undefined);
    assert.equal(model.indexedColors, undefined);
  }
  const xml = text(await save(loaded), part);
  assert.doesNotMatch(xml, /<colors>/);
  assert.match(xml, /<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"\/>/);
});

test('an edit keeps the named style and marks what differs from it', async () => {
  const book = await load(await file());
  const sheet = book.getWorksheet();
  const [good, bold, currency] = ['B1', 'C1', 'D1'].map((address) => sheet.getCell(address));
  sheet.getCell('B2').value = 'also good';
  sheet.getCell('B2').style = good.style;
  good.font = { name: 'Georgia', size: 9 };
  bold.fill = { type: 'pattern', pattern: 'none' };
  currency.numFmt = '0.00';
  let bytes = await save(book);
  for (let i = 0; i < 2; i++) {
    assert.match(formatOf(bytes, 'B1'), /xfId="1" applyFont="1"\/>$/);
    assert.match(formatOf(bytes, 'B2'), /fontId="1" fillId="2" borderId="0" xfId="1"\/>$/);
    assert.match(formatOf(bytes, 'C1'), /fillId="0" .*xfId="1" applyFont="1" applyFill="1"\/>$/);
    assert.match(formatOf(bytes, 'D1'), /numFmtId="2" .*xfId="2" applyNumberFormat="1"\/>$/);
    bytes = await save(await load(bytes));
  }
});

test('rows, columns and their new cells carry a named style', async () => {
  const book = await load(await file());
  const sheet = book.getWorksheet();
  sheet.getColumn(9).style = sheet.getCell('B1').style;
  sheet.getRow(5).style = sheet.getCell('E1').style;
  const again = (await load(await save(book))).getWorksheet();
  again.getCell('I3').value = 1;
  again.getCell('A5').value = 1;
  const bytes = await save(again.workbook);
  assert.match(formatOf(bytes, 'I3'), /xfId="1"/);
  assert.match(formatOf(bytes, 'A5'), /xfId="3"/);
  assert.match(text(bytes, 'xl/worksheets/sheet1.xml'), /<col min="9" max="9"[^>]* style="[1-9]/);
});

test('a quote prefix stays with text and never reaches a formula or number', async () => {
  const book = await load(await file());
  const sheet = book.getWorksheet();
  const cell = sheet.getCell('F1');
  for (const [value, expected] of [
    ['=SUM(A1:A2)', true],
    [{ richText: [{ text: '=x' }] }, true],
    [{ text: '=x', hyperlink: 'https://example.com' }, true],
    [null, true],
    [{ formula: 'SUM(A1:A2)', result: 'text' }, false],
    [12, false],
    [true, false],
    [new Date(0), false],
    ['again', true],
  ]) {
    cell.value = value;
    assert.equal(/quotePrefix="1"/.test(formatOf(await save(book), 'F1')), expected, String(value));
  }
  cell.font = { bold: true };
  assert.match(formatOf(await save(book), 'F1'), /quotePrefix="1"/);
  cell.style = { font: { bold: true } };
  assert.doesNotMatch(formatOf(await save(book), 'F1'), /quotePrefix/);
});

test('cells copied to another workbook stay valid', async () => {
  const source = (await load(await file())).getWorksheet();
  const fresh = new Workbook();
  fresh.addWorksheet('Copy');
  // This target knows a style of the same name, at another position.
  const known = await load(
    await file(
      stylesXml({
        cellStyleXfs: [xf([0, 0, 0, 0]), xf([10, 0, 0, 0]), xf([0, 0, 3, 0], only('Fill'))],
        cellStyles: [
          '<cellStyle name="Normal" xfId="0" builtinId="0"/>',
          '<cellStyle name="Other" xfId="1"/>',
          '<cellStyle name="good" xfId="2" builtinId="26"/>',
        ],
        cellXfs: [xf([0, 0, 0, 0, 0])],
      }),
      1,
    ),
  );
  for (const [target, expected] of [
    [fresh, /fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/],
    [known, /xfId="2" applyFont="1" applyFill="1"/],
  ]) {
    const sheet = target.getWorksheet();
    sheet.getCell('B7').value = 'style';
    sheet.getCell('B7').style = source.getCell('B1').style;
    sheet.getCell('B8').model = { ...source.getCell('B1').model, address: 'B8' };
    sheet.getCell('B9').value = 'spread';
    sheet.getCell('B9').style = { ...source.getCell('B1').style };
    const bytes = await save(target);
    assert.match(formatOf(bytes, 'B7'), expected);
    assert.equal(formatOf(bytes, 'B8'), formatOf(bytes, 'B7'));
    assert.match(formatOf(bytes, 'B9'), /xfId="0"/);
    const count = entries(text(bytes, part), 'cellStyleXfs', 'xf').length;
    for (const format of entries(text(bytes, part), 'cellXfs', 'xf'))
      assert.ok(Number(format.match(/xfId="(\d+)"/)[1]) < count);
    const loaded = (await load(bytes)).getWorksheet();
    assert.equal(loaded.getCell('B7').fill.fgColor.argb, 'FFC6EFCE');
  }
});

test('an unformatted or streamed export has valid references', async () => {
  const book = await load(await file());
  const plain = text(await save(book, { useStyles: false }), part);
  assert.match(plain, /<cellStyleXfs count="1">/);
  assert.match(plain, /<indexedColors>/);
  const loaded = await load(await file());
  const sheet = loaded.getWorksheet();
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const target = writer.addWorksheet('Data');
  target.getCell('A1').value = 'x';
  target.getCell('A1').style = sheet.getCell('B1').style;
  await writer.commit();
  const bytes = writer.stream.read();
  assert.match(formatOf(bytes, 'A1'), /xfId="0"/);
});

test('damaged named styles and palettes are left out', async () => {
  const broken = (changes, end) => file(stylesXml(changes, end));
  const names = async (bytes) =>
    entries(text(await save(await load(bytes)), part), 'cellStyles', 'cellStyle').map(
      (entry) => entry.match(/name="([^"]*)"/)[1],
    );
  const style = (name, id, rest = '') => `<cellStyle name="${name}" xfId="${id}"${rest}/>`;
  const normal = tables.cellStyles[0];
  for (const [list, expected] of [
    // Applications repair a file with two names that differ in case only.
    [
      [normal, style('Good', 1), style('GOOD', 2)],
      ['Standard', 'Good'],
    ],
    [
      [style('Good', 1), normal],
      ['Standard', 'Good'],
    ],
    [
      [normal, style('A', 1), style('B', 1)],
      ['Standard', 'A', 'B'],
    ],
    [[normal, style('', 1), style('x'.repeat(256), 2), style('Far', 99)], ['Standard']],
    [[normal, style('Second', 1, ' builtinId="0"')], ['Standard']],
    [[style('Good', 1)], ['Normal', 'Good']],
    [
      [style('normal', 0), style('Good', 1)],
      ['normal', 'Good'],
    ],
    [['<cellStyle xfId="1"/>', '<cellStyle name="No index"/>'], ['Normal']],
  ])
    assert.deepEqual(await names(await broken({ cellStyles: list })), expected);
  // A cell can point to a style that is missing or has no name.
  const bytes = await broken({ cellXfs: [...tables.cellXfs, xf([0, 1, 2, 0, 77])] });
  const cell = (await load(bytes)).getWorksheet().getCell('B1');
  assert.equal(cell.fill.fgColor.argb, 'FFC6EFCE');
  const odd = await broken({
    cellStyles: [normal, style('Odd', 1, ' builtinId="-3" iLevel="x" hidden="perhaps"')],
  });
  assert.match(text(await save(await load(odd)), part), /<cellStyle name="Odd" xfId="1"\/>/);
  for (const list of [['red'], ['FF000000', ''], []])
    assert.doesNotMatch(
      text(await save(await load(await broken({}, colors(list)))), part),
      /<colors>/,
    );
  // Only 64 colors have an index.
  const long = await load(await broken({}, colors(Array(100).fill('FF00FF00'))));
  assert.equal(long.model.indexedColors.length, 64);
});

test('named styles and palette colors count against the style limit', async () => {
  const count = tables.cellXfs.length + tables.cellStyleXfs.length + tables.cellStyles.length;
  const bytes = await file();
  const total = count + palette.length;
  await new Workbook().xlsx.load(bytes, { limits: { maxStyles: total } });
  await assert.rejects(new Workbook().xlsx.load(bytes, { limits: { maxStyles: total - 1 } }), {
    code: 'LIMIT',
    limit: 'maxStyles',
  });
});

test('a model with invalid named styles or colors is rejected and changes nothing', async () => {
  const book = await load(await file());
  const before = text(await save(book), part);
  const { model } = book;
  const style = {};
  for (const change of [
    { cellStyles: {} },
    { cellStyles: [null] },
    {
      cellStyles: [
        { name: 'Normal', builtinId: 0, style },
        { name: '', style },
      ],
    },
    {
      cellStyles: [
        { name: 'a', style },
        { name: 'A', style },
      ],
    },
    { cellStyles: [{ name: 'a', style: { font: { size: -1 } } }] },
    { cellStyles: [{ name: 'a', style, builtinId: 54 }] },
    { cellStyles: [{ name: 'a', style, iLevel: 8 }] },
    { cellStyles: [{ name: 'a' }] },
    { indexedColors: 'FF000000' },
    { indexedColors: ['red'] },
    { indexedColors: Array(65).fill('FF000000') },
  ])
    assert.throws(() => (book.model = { ...model, ...change }), /Error|Invalid|Expected/);
  for (const bad of [{ cellStyle: 5 }, { cellStyle: '' }, { quotePrefix: 'yes' }]) {
    const cell = book.getWorksheet().getCell('B1');
    assert.throws(() => (cell.model = { ...cell.model, style: bad }), /Invalid|Expected/);
  }
  assert.equal(text(await save(book), part), before);
  book.model = { ...model, cellStyles: undefined, indexedColors: undefined };
  const after = text(await save(book), part);
  assert.match(after, /<cellStyleXfs count="1">/);
  assert.doesNotMatch(after, /xfId="[1-9]|<colors>/);
});
