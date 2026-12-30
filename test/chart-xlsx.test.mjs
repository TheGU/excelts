import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { test } from 'node:test';
import { strFromU8, unzipSync } from 'fflate';
import { stream, Workbook } from '@thegu/excelts';
import { chartNs, main, png, saved } from './kept-fixture.mjs';

/** Months and two columns of numbers. */
function salesBook(options) {
  const book = new Workbook();
  if (options?.date1904) book.properties.date1904 = true;
  const sheet = book.addWorksheet('Data');
  sheet.addRows([
    ['Month', 'North', 'South'],
    ['Jan', 10, 1.5],
    ['Feb', 20, 2.5],
    ['Mar', 30, 3.5],
  ]);
  return { book, sheet };
}
const north = { name: { ref: 'B1' }, categories: 'A2:A4', values: 'B2:B4' };
const south = { name: { ref: 'C1' }, categories: 'A2:A4', values: 'C2:C4' };

/** The markup of the only chart of a workbook. */
async function chartXml(book) {
  const { text } = await saved(book);
  assert.ok(!('xl/charts/chart2.xml' in text));
  return text['xl/charts/chart1.xml'];
}
async function markup(options, prepare) {
  const { book, sheet } = salesBook();
  prepare?.(sheet);
  sheet.addChart({ series: [north], ...options }, 'E2:L20');
  return chartXml(book);
}
const between = (xml, start, end = start.replace('<', '</')) =>
  xml.slice(xml.indexOf(start), xml.indexOf(end) + end.length);
/** The names of the child elements at the top level of a piece of markup. */
function outline(xml) {
  const names = [];
  let depth = 0;
  for (const [tag, close, name, empty] of xml.matchAll(/<(\/?)([\w:]+)[^>]*?(\/?)>/g)) {
    if (close) depth--;
    else if (!depth) names.push(name.replace('c:', ''));
    if (!close && !empty) depth++;
    assert.ok(depth >= 0, tag);
  }
  assert.equal(depth, 0);
  return names;
}
const inside = (xml, name) => between(xml, `<c:${name}>`).slice(name.length + 4, -name.length - 5);

test('a column chart has everything that readers could guess differently', async () => {
  const xml = await markup({
    type: 'column',
    title: 'Sales & costs',
    series: [north, south],
    axes: { category: { title: 'Month' }, value: { title: 'Amount', min: 0, numFmt: '#,##0' } },
  });
  const cache = (format, points) =>
    `<c:numCache><c:formatCode>${format}</c:formatCode><c:ptCount val="3"/>${points.map((value, i) => `<c:pt idx="${i}"><c:v>${value}</c:v></c:pt>`).join('')}</c:numCache>`;
  const texts = (values) =>
    `<c:strCache><c:ptCount val="${values.length}"/>${values.map((value, i) => `<c:pt idx="${i}"><c:v>${value}</c:v></c:pt>`).join('')}</c:strCache>`;
  const series = (index, column, name, points) =>
    `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:tx><c:strRef><c:f>Data!$${column}$1</c:f>${texts([name])}</c:strRef></c:tx><c:invertIfNegative val="0"/><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f>${texts(['Jan', 'Feb', 'Mar'])}</c:strRef></c:cat><c:val><c:numRef><c:f>Data!$${column}$2:$${column}$4</c:f>${cache('General', points)}</c:numRef></c:val></c:ser>`;
  const title = (text, body = '<a:bodyPr/>') =>
    `<c:title><c:tx><c:rich>${body}<a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
  assert.equal(
    xml.replace(/^<\?xml.*?\?>/, ''),
    `<c:chartSpace xmlns:c="${chartNs}" xmlns:a="${main}"><c:roundedCorners val="0"/><c:chart>${title('Sales &amp; costs')}<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series(0, 'B', 'North', [10, 20, 30])}${series(1, 'C', 'South', [1.5, 2.5, 3.5])}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${title('Month')}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="2"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>${title('Amount', '<a:bodyPr rot="-5400000" vert="horz"/>')}<c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`,
  );
});

test('a chart takes its place in the drawing of the sheet', async () => {
  const { book, sheet } = salesBook();
  const image = book.addImage({ extension: 'png', buffer: png() });
  sheet.addImage(image, 'A6:B8');
  sheet.addChart({ type: 'column', series: [north], altText: 'A "small" chart' }, 'E2:L20');
  sheet.addImage(image, 'A9:B11');
  sheet.addChart(
    { type: 'pie', series: [north] },
    { tl: { col: 1, row: 1 }, ext: { width: 200, height: 100 } },
  );
  sheet.addChart(
    { type: 'pie', series: [north] },
    { tl: { col: 1, row: 1 }, ext: { width: 200, height: 100 }, editAs: 'absolute' },
  );
  const { text } = await saved(book);
  const drawing = text['xl/drawings/drawing1.xml'];
  assert.deepEqual(
    Array.from(drawing.matchAll(/<xdr:cNvPr id="(\d+)" name="(\w+)/g), ([, id, name]) => id + name),
    ['1Picture', '3Chart', '2Picture', '4Chart', '5Chart'],
  );
  const frame = (id, rel, extra = '') =>
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id}"${extra}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${chartNs}"><c:chart xmlns:c="${chartNs}" r:id="${rel}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>`;
  const corner = (name, col, row) =>
    `<xdr:${name}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${name}>`;
  const [first, second, third] = drawing
    .split(/(?=<xdr:(?:one|two)CellAnchor)/)
    .filter((anchor) => anchor.includes('graphicFrame'));
  assert.equal(
    first,
    `<xdr:twoCellAnchor editAs="oneCell">${corner('from', 4, 1)}${corner('to', 12, 20)}${frame(3, 'rId2', ' descr="A &quot;small&quot; chart"')}</xdr:twoCellAnchor>`,
  );
  assert.equal(
    second,
    `<xdr:oneCellAnchor>${corner('from', 1, 1)}<xdr:ext cx="1905000" cy="952500"/>${frame(4, 'rId3')}</xdr:oneCellAnchor>`,
  );
  assert.match(third, /^<xdr:twoCellAnchor editAs="absolute">.*<xdr:to><xdr:col>4<.*rId4/);
  assert.ok('xl/charts/chart3.xml' in text);
  assert.match(
    text['[Content_Types].xml'],
    /PartName="\/xl\/charts\/chart1.xml" ContentType="application\/vnd.openxmlformats-officedocument.drawingml.chart\+xml"/,
  );
});

test('a chart follows its range', async () => {
  const { book, sheet } = salesBook();
  const chart = sheet.addChart({ type: 'pie', series: [north] }, 'E2:L20');
  chart.range.tl.col = 2;
  const sized = sheet.addChart(
    { type: 'pie', series: [north] },
    { tl: { col: 0, row: 0 }, ext: { width: 10, height: 10 } },
  );
  sized.range.ext.width = 20;
  const { text } = await saved(book);
  assert.match(text['xl/drawings/drawing1.xml'], /<xdr:from><xdr:col>2</);
  assert.match(text['xl/drawings/drawing1.xml'], /<xdr:ext cx="190500" cy="95250"\/>/);
  chart.range.br.row = 0;
  await assert.rejects(book.xlsx.writeBuffer(), /Invalid chart rectangle/);
});

test('each type has its own elements in the order of the schema', async () => {
  const common = ['idx', 'order', 'tx'];
  const layouts = {
    column: [
      'barChart',
      ['barDir', 'grouping', 'varyColors', 'ser', 'axId', 'axId'],
      [...common, 'invertIfNegative', 'cat', 'val'],
    ],
    bar: [
      'barChart',
      ['barDir', 'grouping', 'varyColors', 'ser', 'axId', 'axId'],
      [...common, 'invertIfNegative', 'cat', 'val'],
    ],
    line: [
      'lineChart',
      ['grouping', 'varyColors', 'ser', 'marker', 'axId', 'axId'],
      [...common, 'marker', 'cat', 'val', 'smooth'],
    ],
    area: [
      'areaChart',
      ['grouping', 'varyColors', 'ser', 'axId', 'axId'],
      [...common, 'cat', 'val'],
    ],
    pie: ['pieChart', ['varyColors', 'ser', 'firstSliceAng'], [...common, 'cat', 'val']],
    doughnut: [
      'doughnutChart',
      ['varyColors', 'ser', 'firstSliceAng', 'holeSize'],
      [...common, 'cat', 'val'],
    ],
    scatter: [
      'scatterChart',
      ['scatterStyle', 'varyColors', 'ser', 'axId', 'axId'],
      [...common, 'spPr', 'xVal', 'yVal', 'smooth'],
    ],
  };
  for (const [type, [group, parts, ser]] of Object.entries(layouts)) {
    const xml = await markup({ type });
    const axes = parts.includes('axId') ? (type === 'scatter' ? 'valAx valAx' : 'catAx valAx') : '';
    assert.equal(
      outline(inside(xml, 'plotArea')).join(' '),
      ['layout', group, axes].filter(Boolean).join(' '),
    );
    assert.deepEqual(outline(inside(xml, group)), parts);
    assert.deepEqual(outline(inside(xml, 'ser')), ser);
    assert.match(xml, new RegExp(`<c:varyColors val="${axes ? 0 : 1}"/>`));
    assert.match(
      xml,
      /<c:chart><c:autoTitleDeleted val="1"\/>.*<c:legendPos val="b"\/><c:overlay val="0"\/>/,
    );
    assert.equal(xml.match(/<c:delete val="0"\/>/g)?.length ?? 0, axes ? 2 : 0);
    assert.equal(xml.match(/<c:majorGridlines\/>/g)?.length ?? 0, axes ? 1 : 0);
  }
  const bar = await markup({ type: 'bar' });
  assert.match(bar, /<c:barDir val="bar"\/>/);
  assert.match(bar, /<c:catAx>.*<c:axPos val="l"\/>.*<\/c:catAx><c:valAx>.*<c:axPos val="b"\/>/);
  for (const type of ['area', 'scatter'])
    assert.match(await markup({ type }), /<c:crossBetween val="midCat"\/>/);
});

test('stacked charts', async () => {
  for (const type of ['column', 'bar', 'line', 'area']) {
    const bars = type === 'column' || type === 'bar';
    const plain = bars ? 'clustered' : 'standard';
    for (const [stacked, grouping] of [
      [false, plain],
      [true, 'stacked'],
      ['percent', 'percentStacked'],
    ]) {
      const xml = await markup({ type, stacked, series: [north, south] });
      assert.match(xml, new RegExp(`<c:grouping val="${grouping}"/>`));
      assert.equal(xml.includes('</c:ser><c:overlap val="100"/>'), bars && !!stacked);
      assert.equal(xml.includes('formatCode="0%" sourceLinked="1"'), stacked === 'percent');
    }
  }
});

test('markers and lines', async () => {
  const none = '<c:marker><c:symbol val="none"/></c:marker>';
  const hidden = '<c:spPr><a:ln w="28575"><a:noFill/></a:ln></c:spPr>';
  const has = async (options) => {
    const ser = inside(await markup(options), 'ser');
    return [ser.includes(none), ser.includes(hidden)];
  };
  assert.deepEqual(await has({ type: 'line' }), [true, false]);
  assert.deepEqual(await has({ type: 'line', markers: true }), [false, false]);
  assert.deepEqual(await has({ type: 'scatter' }), [false, true]);
  assert.deepEqual(await has({ type: 'scatter', lines: true }), [false, false]);
  assert.deepEqual(await has({ type: 'scatter', lines: true, markers: false }), [true, false]);
});

test('colors of series', async () => {
  const fill = (inner) => `<a:solidFill>${inner}</a:solidFill>`;
  const red = fill('<a:srgbClr val="FF0000"/>');
  const properties = async (type, color, options) =>
    inside(await markup({ type, series: [{ ...north, color }], ...options }), 'ser').match(
      /<\/c:tx>(.*?)(?:<c:invertIfNegative|<c:cat>|<c:xVal>)/,
    )[1];
  const argb = { argb: '80FF0000' };
  for (const type of ['column', 'bar', 'area', 'pie', 'doughnut'])
    assert.equal(await properties(type, argb), `<c:spPr>${red}</c:spPr>`);
  const line = `<c:spPr><a:ln w="28575" cap="rnd">${red}</a:ln></c:spPr>`;
  const marker = `<c:marker><c:spPr>${red}<a:ln>${red}</a:ln></c:spPr></c:marker>`;
  const none = '<c:marker><c:symbol val="none"/></c:marker>';
  assert.equal(await properties('line', argb), line + none);
  assert.equal(await properties('line', argb, { markers: true }), line + marker);
  assert.equal(
    await properties('scatter', argb),
    '<c:spPr><a:ln w="28575"><a:noFill/></a:ln></c:spPr>' + marker,
  );
  assert.equal(await properties('scatter', argb, { lines: true }), line + marker);
  for (const [color, inner] of [
    [{ theme: 0 }, '<a:schemeClr val="bg1"/>'],
    [{ theme: 1 }, '<a:schemeClr val="tx1"/>'],
    [{ theme: 4 }, '<a:schemeClr val="accent1"/>'],
    [{ theme: 11 }, '<a:schemeClr val="folHlink"/>'],
    [
      { theme: 5, tint: 0.4 },
      '<a:schemeClr val="accent2"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr>',
    ],
    [{ theme: 5, tint: -0.25 }, '<a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr>'],
    [{ argb: '4472C4', tint: -0.5 }, '<a:srgbClr val="4472C4"><a:lumMod val="50000"/></a:srgbClr>'],
  ])
    assert.equal(await properties('column', color), `<c:spPr>${fill(inner)}</c:spPr>`);
});

test('legend, data labels and axis settings', async () => {
  for (const [legend, position] of Object.entries({ right: 'r', left: 'l', top: 't', bottom: 'b' }))
    assert.match(
      await markup({ type: 'pie', legend }),
      new RegExp(`<c:legendPos val="${position}`),
    );
  assert.doesNotMatch(await markup({ type: 'pie', legend: false }), /legend/);

  const labels = (flags, extra = '') =>
    `<c:dLbls>${['LegendKey', 'Val', 'CatName', 'SerName', 'Percent', 'BubbleSize'].map((name) => `<c:show${name} val="${flags.includes(name) ? 1 : 0}"/>`).join('')}${extra}</c:dLbls>`;
  const column = await markup({
    type: 'column',
    series: [north, south],
    dataLabels: { value: true, series: true, category: false },
  });
  assert.equal(column.split(labels(['Val', 'SerName']) + '<c:cat>').length, 3);
  const pie = await markup({ type: 'pie', dataLabels: { percent: true, category: true } });
  assert.ok(pie.includes(labels(['Percent', 'CatName'], '<c:showLeaderLines val="1"/>')));
  for (const dataLabels of [{}, { value: false }])
    assert.doesNotMatch(await markup({ type: 'line', dataLabels }), /dLbls/);

  const xml = await markup({
    type: 'scatter',
    axes: {
      category: { min: -1, max: 5, majorUnit: 0.5, gridlines: true, numFmt: '0.0" kg"' },
      value: { reverse: true, gridlines: false },
    },
  });
  const [, x, y] = xml.split('<c:valAx>');
  assert.match(x, /<c:orientation val="minMax"\/><c:max val="5"\/><c:min val="-1"\/><\/c:scaling>/);
  assert.match(x, /<c:axPos val="t"\/><c:majorGridlines\/>/);
  assert.match(x, /<c:numFmt formatCode="0.0&quot; kg&quot;" sourceLinked="0"\/>/);
  assert.match(x, /<c:crossBetween val="midCat"\/><c:majorUnit val="0.5"\/>/);
  assert.match(y, /<c:orientation val="maxMin"\/><\/c:scaling>/);
  assert.match(y, /<c:axPos val="l"\/><c:numFmt/);
});

test('titles from cells and titles with several lines', async () => {
  const cell = (ref, text, extra = '') =>
    `<c:title><c:tx><c:strRef><c:f>${ref}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${text}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay val="0"/>${extra}</c:title>`;
  const turned =
    '<c:txPr><a:bodyPr rot="-5400000" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>';
  const xml = await markup({
    type: 'column',
    title: { ref: 'B1' },
    axes: { category: { title: { ref: 'A1' } }, value: { title: { ref: 'C1' } } },
  });
  assert.ok(
    xml.includes(`<c:chart>${cell('Data!$B$1', 'North')}<c:autoTitleDeleted val="0"/>`),
    xml,
  );
  assert.ok(xml.includes(cell('Data!$A$1', 'Month')));
  assert.ok(xml.includes(cell('Data!$C$1', 'South', turned)));
  const lines = await markup({ type: 'pie', title: 'One\nTwo\r\n\nFour <4>' });
  assert.deepEqual(
    Array.from(
      between(lines, '<c:title>').matchAll(/<a:p>.*?<\/a:p>/g),
      ([paragraph]) => /<a:t>(.*)<\/a:t>/.exec(paragraph)?.[1],
    ),
    ['One', 'Two', undefined, 'Four &lt;4&gt;'],
  );
  assert.match(await markup({ type: 'pie', title: '' }), /<c:chart><c:autoTitleDeleted val="1"\/>/);
  const named = await markup({ type: 'pie', series: [{ ...north, name: 'A & B' }] });
  assert.ok(named.includes('<c:tx><c:v>A &amp; B</c:v></c:tx>'));
});

// Below grouped column headers, D2 shows the text of D1 but is empty in the file.
test('a name or title from a merged area reads its first cell', async () => {
  const grouped = (sheet) => {
    sheet.columns = [
      { header: 'Region', key: 'region' },
      { header: '2026', children: [{ header: 'Q1' }, { header: 'Q2' }] },
      { header: 'Sum' },
    ];
    sheet.addRow(['East', 1, 2, 3]);
    assert.equal(sheet.getCell('D2').value, 'Sum');
    sheet.addChart(
      {
        type: 'column',
        title: { ref: 'C1' },
        series: [
          { name: { ref: 'B2' }, values: 'B3' },
          { name: { ref: 'D2' }, values: 'D3' },
        ],
      },
      'F1:L9',
    );
  };
  const names = (xml) =>
    [...xml.matchAll(/<c:tx><c:strRef><c:f>([^<]*)<.*?<\/c:strRef>/g)].map(([text, ref]) => [
      ref,
      /<c:v>([^<]*)</.exec(text)?.[1],
    ]);
  const book = new Workbook();
  grouped(book.addWorksheet('Data'));
  assert.deepEqual(names(await chartXml(book)), [
    ['Data!$B$1', '2026'],
    ['Data!$B$2', 'Q1'],
    ['Data!$D$1', 'Sum'],
  ]);
  const bytes = await streamed((writer) => {
    const sheet = writer.addWorksheet('Data');
    grouped(sheet);
    sheet.commit();
  });
  assert.deepEqual(names(strFromU8(unzipSync(bytes)['xl/charts/chart1.xml'])), [
    ['Data!$B$1', undefined],
    ['Data!$B$2', undefined],
    ['Data!$D$1', undefined],
  ]);
});

test('references name their sheet', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('First');
  const other = book.addWorksheet("It's & 5");
  sheet.addChart(
    { type: 'column', series: [{ values: 'B3:$B$2', categories: "'IT''S & 5'!A1:C1", name: 'n' }] },
    'A1:B2',
  );
  sheet.name = 'My data';
  const formulas = async () =>
    Array.from((await chartXml(book)).matchAll(/<c:f>(.*?)<\/c:f>/g), ([, text]) => text);
  assert.deepEqual(await formulas(), ["'It''s &amp; 5'!$A$1:$C$1", "'My data'!$B$2:$B$3"]);
  assert.equal(sheet.getCharts()[0].options.series[0].values, 'B3:$B$2');
  sheet.name = 'R1';
  assert.equal((await formulas())[1], "'R1'!$B$2:$B$3");
  book.removeWorksheet(other.id);
  await assert.rejects(book.xlsx.writeBuffer(), (error) => {
    assert.ok(error instanceof RangeError);
    assert.match(error.message, /column chart at A1 of R1.*IT'S & 5/);
    return true;
  });
  book.addWorksheet("it's & 5");
  assert.equal((await formulas())[0], "'it''s &amp; 5'!$A$1:$C$1");
});

const points = (xml, tag) =>
  Array.from(
    between(xml, `<c:${tag}>`).matchAll(
      /<c:pt idx="(\d+)"(?: formatCode="(.*?)")?><c:v>(.*?)<\/c:v>/g,
    ),
    ([, i, format, v]) => (format === undefined ? [Number(i), v] : [Number(i), v, format]),
  );
async function cached(values, prepare, tag = 'val', options) {
  const { book, sheet } = salesBook(options);
  values.forEach((value, i) => (sheet.getCell(i + 1, 5).value = value));
  prepare?.(sheet);
  const range = `E1:E${values.length}`;
  sheet.addChart({ type: 'column', series: [{ values: range, categories: range }] }, 'G1:K9');
  const xml = await chartXml(book);
  const ref = between(xml, `<c:${tag}>`);
  return {
    points: points(xml, tag),
    count: Number(/<c:ptCount val="(\d+)"/.exec(ref)[1]),
    format: /<c:formatCode>(.*?)</.exec(ref)?.[1],
    kind: /<c:(str|num)Ref>/.exec(ref)[1],
    xml,
  };
}

test('caches hold the values of the cells', async () => {
  const numbers = await cached([
    1,
    null,
    { formula: '1+1', result: 2.5 },
    { formula: '1/0', result: { error: '#DIV/0!' } },
    { error: '#N/A' },
    { formula: 'A1' },
    { text: 'link', hyperlink: 'https://example.org' },
    true,
    { formula: 'TODAY()', result: new Date(Date.UTC(2024, 0, 2)) },
    'text',
    -1e21,
  ]);
  assert.equal(numbers.count, 11);
  assert.equal(numbers.format, 'General');
  // As in Excel, a text counts as zero.
  assert.deepEqual(
    numbers.points.map(([i, value]) => [i, Number(value)]),
    [
      [0, 1],
      [2, 2.5],
      [6, 0],
      [7, 1],
      [8, 45293],
      [9, 0],
      [10, -1e21],
    ],
  );
  const texts = await cached(
    [
      'A & B',
      null,
      { richText: [{ text: 'C' }, { font: { bold: true }, text: 'D' }] },
      { formula: '"x"', result: 'y' },
      5,
      { error: '#N/A' },
      false,
      { text: 'link', hyperlink: 'https://example.org' },
    ],
    undefined,
    'cat',
  );
  assert.equal(texts.kind, 'str');
  assert.equal(texts.count, 8);
  assert.deepEqual(texts.points, [
    [0, 'A &amp; B'],
    [2, 'CD'],
    [3, 'y'],
    [4, '5'],
    [6, 'FALSE'],
    [7, 'link'],
  ]);
  const categories = await cached([1, 2], undefined, 'cat');
  assert.deepEqual(
    [categories.kind, categories.points],
    [
      'num',
      [
        [0, '1'],
        [1, '2'],
      ],
    ],
  );
  const blank = await cached([null, null], undefined, 'cat');
  assert.deepEqual([blank.kind, blank.count, blank.points], ['num', 2, []]);
});

test('caches hold number formats and serial dates of the workbook calendar', async () => {
  const day = new Date(Date.UTC(2024, 0, 2));
  const dates = await cached([day, day, 5], (sheet) => {
    sheet.getCell('E1').numFmt = 'd mmm "x"';
  });
  assert.equal(dates.format, 'd mmm "x"');
  assert.deepEqual(dates.points, [
    [0, '45293'],
    [1, '45293', 'm/d/yyyy'],
    [2, '5', 'General'],
  ]);
  assert.match(
    dates.xml,
    /<c:valAx>.*<c:numFmt formatCode="d mmm &quot;x&quot;" sourceLinked="1"\/>/,
  );
  assert.match(
    dates.xml,
    /<c:catAx>.*<c:numFmt formatCode="d mmm &quot;x&quot;" sourceLinked="1"\/>/,
  );
  assert.doesNotMatch(dates.xml, /date1904/);
  const other = await cached([day], undefined, 'val', { date1904: true });
  assert.deepEqual([other.format, other.points], ['m/d/yyyy', [[0, '43831']]]);
  assert.match(other.xml, /<c:chartSpace[^>]*><c:date1904 val="1"\/><c:roundedCorners/);
});

test('hidden and merged cells are not plotted', async () => {
  const hidden = await cached([1, 2, 3, 4], (sheet) => (sheet.getRow(2).hidden = true));
  assert.equal(hidden.count, 3);
  assert.deepEqual(hidden.points, [
    [0, '1'],
    [1, '3'],
    [2, '4'],
  ]);
  const column = await cached([1, 2], (sheet) => (sheet.getColumn(5).hidden = true));
  assert.deepEqual([column.count, column.points], [0, []]);
  const merged = await cached([1, 2, 3], (sheet) => sheet.mergeCells('E1:E2'));
  assert.deepEqual(merged.points, [
    [0, '1'],
    [2, '3'],
  ]);
});

test('reading the cells leaves the sheets as they were', async () => {
  const { book, sheet } = salesBook();
  const other = book.addWorksheet('Other');
  sheet.addChart(
    {
      type: 'line',
      title: { ref: 'Z100' },
      series: [{ values: 'Other!B2:B400', categories: 'Other!A1:XFD1' }],
    },
    'A1:B2',
  );
  const before = JSON.stringify(book.model);
  await book.xlsx.writeBuffer();
  assert.equal(JSON.stringify(book.model), before);
  assert.equal(other.actualRowCount, 0);
  assert.equal(other.rowCount, 0);
  assert.equal(sheet.rowCount, 4);
});

async function streamed(build) {
  const output = new PassThrough();
  const chunks = [];
  output.on('data', (chunk) => chunks.push(chunk));
  const book = new stream.xlsx.WorkbookWriter({ stream: output, useStyles: true });
  await build(book);
  await book.commit();
  return Buffer.concat(chunks);
}

test('the streaming writer writes charts without caches', async () => {
  const bytes = await streamed((book) => {
    const sheet = book.addWorksheet('Data');
    sheet.addChart(
      { type: 'column', title: { ref: 'B1' }, series: [{ ...north, values: 'Later!B2:B4' }] },
      'E2:L20',
    );
    const gone = sheet.addChart({ type: 'pie', series: [north] }, 'E2:L20');
    assert.equal(sheet.getCharts().length, 2);
    assert.equal(sheet.removeChart(gone), true);
    sheet.addRow(['Month', 'North']).commit();
    sheet.commit();
    assert.throws(() => sheet.addChart({ type: 'pie', series: [north] }, 'A1'), /committed/);
    assert.throws(() => sheet.removeChart(sheet.getCharts()[0]), /committed/);
    assert.equal(sheet.getCharts().length, 1);
    book.addWorksheet('Later').addRow([1, 2]).commit();
  });
  const files = unzipSync(bytes);
  const xml = strFromU8(files['xl/charts/chart1.xml']);
  assert.ok(!('xl/charts/chart2.xml' in files));
  assert.doesNotMatch(xml, /Cache/);
  assert.match(xml, /<c:strRef><c:f>Data!\$B\$1<\/c:f><\/c:strRef>/);
  assert.match(xml, /<c:cat><c:numRef><c:f>Data!\$A\$2:\$A\$4<\/c:f><\/c:numRef><\/c:cat>/);
  assert.match(xml, /<c:val><c:numRef><c:f>Later!\$B\$2:\$B\$4<\/c:f><\/c:numRef><\/c:val>/);
  const loaded = await new Workbook().xlsx.load(bytes);
  assert.equal(loaded.getWorksheet('Data').getCharts()[0].type, 'column');

  await assert.rejects(
    streamed((book) =>
      book.addWorksheet('Data').addChart({ type: 'pie', series: [{ values: 'No!A1' }] }, 'A1'),
    ),
    /pie chart at A1 of Data.*No/,
  );
});
