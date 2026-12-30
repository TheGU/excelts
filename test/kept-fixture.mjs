import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook } from '@thegu/excelts';

const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const main = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const chartNs = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
export const compatibility = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const packageNs = 'http://schemas.openxmlformats.org/package/2006';
const type = 'application/vnd.openxmlformats-officedocument.';

export const png = () =>
  Uint8Array.from(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
      'base64',
    ),
  );

// The folder and content type of each kind that the fixtures use.
const kinds = {
  chart: ['charts/chart', type + 'drawingml.chart+xml'],
  chartEx: [
    'charts/chartEx',
    'application/vnd.ms-office.chartex+xml',
    'http://schemas.microsoft.com/office/2014/relationships/chartEx',
  ],
  chartStyle: [
    'charts/style',
    'application/vnd.ms-office.chartstyle+xml',
    'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
  ],
  chartColorStyle: [
    'charts/colors',
    'application/vnd.ms-office.chartcolorstyle+xml',
    'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
  ],
  chartUserShapes: ['drawings/shapes', type + 'drawingml.chartshapes+xml'],
  diagramData: ['diagrams/data', type + 'drawingml.diagramData+xml'],
  diagramLayout: ['diagrams/layout', type + 'drawingml.diagramLayout+xml'],
  diagramQuickStyle: ['diagrams/quickStyle', type + 'drawingml.diagramStyle+xml'],
  diagramColors: ['diagrams/colors', type + 'drawingml.diagramColors+xml'],
  diagramDrawing: [
    'diagrams/drawing',
    'application/vnd.ms-office.drawingml.diagramDrawing+xml',
    'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
  ],
  pivotTable: ['pivotTables/pivotTable', type + 'spreadsheetml.pivotTable+xml'],
  pivotCacheDefinition: [
    'pivotCache/pivotCacheDefinition',
    type + 'spreadsheetml.pivotCacheDefinition+xml',
  ],
  pivotCacheRecords: ['pivotCache/pivotCacheRecords', type + 'spreadsheetml.pivotCacheRecords+xml'],
};

const relationship = ([id, kind, target, mode]) =>
  `<Relationship Id="${id}" Type="${kinds[kind]?.[2] ?? `${office}/${kind}`}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`;
export const rels = (records) =>
  `<Relationships xmlns="${packageNs}/relationships">${records.map(relationship).join('')}</Relationships>`;

/** The declarations on the root of a drawing that Excel writes. */
export const declarations = `xmlns:xdr="${drawingNs}" xmlns:a="${main}"`;
export const corners = (col, row, width = 4, height = 6) =>
  `<xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:from>` +
  `<xdr:to><xdr:col>${col + width}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + height}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`;
export const anchor = (object, col = 1, row = 1) =>
  `<xdr:twoCellAnchor>${corners(col, row)}${object}<xdr:clientData/></xdr:twoCellAnchor>`;

const size = '<a:off x="609600" y="190500"/><a:ext cx="2438400" cy="1143000"/>';
export const shape = (id, text, extra = '') =>
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="Shape ${id}"${extra ? `>${extra}</xdr:cNvPr>` : '/>'}<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm>${size}</a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`;
export const picture = (id, rel, extra = '') =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Photo ${id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${office}" r:embed="${rel}"/>${extra}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm>${size}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;
export const frame = (id, graphic, uri = chartNs) =>
  `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Object ${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></xdr:graphicFrame>`;
export const chartFrame = (id, rel) =>
  frame(id, `<c:chart xmlns:c="${chartNs}" xmlns:r="${office}" r:id="${rel}"/>`);

export const chart = (title, extra = '') =>
  `<c:chartSpace xmlns:c="${chartNs}" xmlns:a="${main}" xmlns:r="${office}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Data!$A$1:$A$3</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart>${extra}</c:chartSpace>`;

const place = (name) => {
  const [, kind, number] = /^([a-z]+)(\d+)$/i.exec(name) ?? [];
  return kinds[kind] ? { path: `xl/${kinds[kind][0]}${number}.xml`, kind } : { path: 'xl/' + name };
};
/** Parts are named by kind and number, such as `chart1`, or by their path below xl/. */
function addParts(files, parts, below) {
  const known = (records) =>
    records.map(([id, kind, name, mode]) => [
      id,
      kind,
      name in parts || name in below ? '/' + place(name).path : name,
      mode,
    ]);
  let types = '';
  for (const [name, content] of Object.entries(parts)) {
    const { path, kind } = place(name);
    files[path] = typeof content === 'string' ? strToU8(content) : content;
    if (kind) types += `<Override PartName="/${path}" ContentType="${kinds[kind][1]}"/>`;
    if (path.endsWith('.xlsx'))
      types += `<Override PartName="/${path}" ContentType="${type}spreadsheetml.sheet"/>`;
  }
  for (const [name, records] of Object.entries(below))
    files[place(name).path.replace(/([^/]+)$/, '_rels/$1.rels')] = strToU8(rels(known(records)));
  const list = '[Content_Types].xml';
  files[list] = strToU8(strFromU8(files[list]).replace('</Types>', types + '</Types>'));
}

/** Put a drawing on the first sheet of a small workbook. */
export async function drawingFile({
  anchors,
  links = [],
  parts = {},
  below = {},
  root = declarations,
  tag = 'xdr:wsDr',
  edit,
}) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.addRows([[1], [3], [2]]);
  book.addWorksheet('Other').getCell('A1').value = 'other';
  sheet.addImage(book.addImage({ extension: 'png', buffer: png() }), 'A1:B2');
  const files = unzipSync(await book.xlsx.writeBuffer());
  addParts(
    files,
    { 'drawings/drawing1.xml': `<${tag} ${root}>${anchors}</${tag}>`, ...parts },
    { 'drawings/drawing1.xml': links, ...below },
  );
  edit?.(files);
  return zipSync(files);
}

export async function resave(bytes, options) {
  const book = await new Workbook().xlsx.load(bytes, options);
  return { book, ...(await saved(book)) };
}
/** The text of every written part, after a check that each reference leads to a part. */
export async function saved(book) {
  const bytes = await book.xlsx.writeBuffer();
  const files = unzipSync(bytes);
  const text = Object.fromEntries(
    Object.entries(files).map(([name, content]) => [name, strFromU8(content)]),
  );
  const types = text['[Content_Types].xml'];
  for (const [name, content] of Object.entries(text)) {
    const extension = name.slice(name.lastIndexOf('.') + 1);
    assert.ok(
      name === '[Content_Types].xml' ||
        types.includes(`PartName="/${name}"`) ||
        types.includes(`Extension="${extension}"`),
      name,
    );
    if (!name.endsWith('.rels')) continue;
    for (const [record, path] of content.matchAll(/<[^>]*Target="([^"#]*)"[^>]*>/g)) {
      if (!path || record.includes('TargetMode="External"')) continue;
      const url = new URL(path, new URL(name.replace(/_rels\/[^/]*$/, ''), 'file:///'));
      assert.ok(url.pathname.slice(1) in files, `${name} refers to ${path}`);
    }
  }
  return { bytes, files, text };
}

export const diagramNs = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const drawnNs = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
/** The parts of a small SmartArt object. Its data names the drawn copy by an ID of the sheet's drawing. */
export function smartArt(number, drawn, text = 'Step') {
  const plain = (name, inside = '') =>
    `<dgm:${name} xmlns:dgm="${diagramNs}" xmlns:a="${main}"${inside}`;
  return {
    [`diagramData${number}`]: `${plain('dataModel')}><dgm:ptLst><dgm:pt modelId="0" type="doc"><dgm:prSet loTypeId="urn:microsoft.com/office/officeart/2005/8/layout/default" qsTypeId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1" csTypeId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2"/><dgm:spPr/></dgm:pt><dgm:pt modelId="1"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="2" srcId="0" destId="1" srcOrd="0" destOrd="0"/></dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="${drawnNs}"><dsp:dataModelExt xmlns:dsp="${drawnNs}" relId="${drawn}" minVer="${diagramNs}"/></a:ext></dgm:extLst></dgm:dataModel>`,
    [`diagramLayout${number}`]: `${plain('layoutDef', ' uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/default"')}><dgm:layoutNode/></dgm:layoutDef>`,
    [`diagramQuickStyle${number}`]: plain('styleDef') + '/>',
    [`diagramColors${number}`]: plain('colorsDef') + '/>',
    [`diagramDrawing${number}`]: `<dsp:drawing xmlns:dsp="${drawnNs}" xmlns:a="${main}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/><dsp:sp modelId="1"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>`,
  };
}
export const smartArtFrame = (id, [data, layout, style, colors]) =>
  frame(
    id,
    `<dgm:relIds xmlns:dgm="${diagramNs}" xmlns:r="${office}" r:dm="${data}" r:lo="${layout}" r:qs="${style}" r:cs="${colors}"/>`,
    diagramNs,
  ).replaceAll('<a:ext cx="0" cy="0"/>', '<a:ext cx="2400000" cy="1200000"/>');
export const smartArtLinks = (number, prefix) => [
  [prefix + '1', 'diagramData', 'diagramData' + number],
  [prefix + '2', 'diagramLayout', 'diagramLayout' + number],
  [prefix + '3', 'diagramQuickStyle', 'diagramQuickStyle' + number],
  [prefix + '4', 'diagramColors', 'diagramColors' + number],
  [prefix + '5', 'diagramDrawing', 'diagramDrawing' + number],
];
export const group = (id, inside) =>
  `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="Group ${id}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>${size}<a:chOff x="609600" y="190500"/><a:chExt cx="2438400" cy="1143000"/></a:xfrm></xdr:grpSpPr>${inside}</xdr:grpSp>`;
export const connector = (id, from, to) =>
  `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="Connector ${id}"/><xdr:cNvCxnSpPr><a:stCxn id="${from}" idx="4"/><a:endCxn id="${to}" idx="0"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:xfrm>${size}</a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="19050"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></xdr:spPr></xdr:cxnSp>`;

export const pivotTable = (name, cacheId, extra = '') =>
  `<pivotTableDefinition xmlns="${spreadsheet}" name="${name}" cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0"><location ref="A3:B6" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="2"><pivotField axis="axisRow" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField dataField="1" numFmtId="170" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems><colItems count="1"><i/></colItems><dataFields count="1"><dataField name="Sum of Amount" fld="1" baseField="0" baseItem="0" numFmtId="180"/></dataFields><formats count="2"><format dxfId="1"><pivotArea outline="0" collapsedLevelsAreSubtotals="1" fieldPosition="0"/></format><format dxfId="9"><pivotArea type="all" dataOnly="0" outline="0" fieldPosition="0"/></format></formats>${extra}<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`;
export const pivotCache = (
  source = '<worksheetSource ref="A1:B4" sheet="Data"/>',
  kind = 'worksheet',
) =>
  `<pivotCacheDefinition xmlns="${spreadsheet}" xmlns:r="${office}" r:id="rId1" refreshedBy="Test" refreshedDate="45000" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="3"><cacheSource type="${kind}">${source}</cacheSource><cacheFields count="2"><cacheField name="Region" numFmtId="0"><sharedItems count="2"><s v="East"/><s v="West"/></sharedItems></cacheField><cacheField name="Amount" numFmtId="170"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="5" maxValue="20"/></cacheField></cacheFields></pivotCacheDefinition>`;
export const pivotRecords = `<pivotCacheRecords xmlns="${spreadsheet}" count="3"><r><x v="0"/><n v="10"/></r><r><x v="1"/><n v="20"/></r><r><x v="0"/><n v="5"/></r></pivotCacheRecords>`;

/** A workbook with a pivot table on each of two sheets, which share one cache. */
export async function pivotFile({
  tables = [['pivotTable1'], ['pivotTable2']],
  parts,
  below,
  caches = { 7: 'pivotCacheDefinition1' },
  edit,
} = {}) {
  const book = new Workbook();
  book.addWorksheet('Data').addRows([
    ['Region', 'Amount'],
    ['East', 10],
    ['West', 20],
    ['East', 5],
  ]);
  for (const name of ['First', 'Second'])
    book.addWorksheet(name).insertRows(3, [
      ['Row Labels', 'Sum of Amount'],
      ['East', 15],
      ['West', 20],
      ['Grand Total', 35],
    ]);
  const files = unzipSync(await book.xlsx.writeBuffer());
  addParts(
    files,
    parts ?? {
      pivotTable1: pivotTable('PivotTable1', 7),
      pivotTable2: pivotTable('PivotTable2', 7),
      pivotCacheDefinition1: pivotCache(),
      pivotCacheRecords1: pivotRecords,
    },
    {
      ...(below ?? {
        pivotTable1: [['rId1', 'pivotCacheDefinition', 'pivotCacheDefinition1']],
        pivotTable2: [['rId1', 'pivotCacheDefinition', 'pivotCacheDefinition1']],
        pivotCacheDefinition1: [['rId1', 'pivotCacheRecords', 'pivotCacheRecords1']],
      }),
      ...Object.fromEntries(
        tables.map((names, i) => [
          `worksheets/sheet${i + 2}.xml`,
          names.map((name, n) => ['rId' + (n + 1), 'pivotTable', name]),
        ]),
      ),
    },
  );
  const change = (name, from, to) => {
    const text = strFromU8(files[name]);
    assert.match(text, from);
    files[name] = strToU8(text.replace(from, to));
  };
  change(
    'xl/styles.xml',
    /<fonts/,
    '<numFmts count="2"><numFmt numFmtId="170" formatCode="0.0&quot; t&quot;"/><numFmt numFmtId="180" formatCode="0.00&quot; kg&quot;"/></numFmts><fonts',
  );
  change(
    'xl/styles.xml',
    /<dxfs count="0"><\/dxfs>/,
    '<dxfs count="2"><dxf><font><i/></font></dxf><dxf><font><b/><color rgb="FFC00000"/></font></dxf></dxfs>',
  );
  const listed = Object.entries(caches);
  change(
    'xl/workbook.xml',
    /<\/workbook>/,
    `<pivotCaches>${listed.map(([id], i) => `<pivotCache cacheId="${id}" r:id="cache${i}"/>`).join('')}</pivotCaches></workbook>`,
  );
  change(
    'xl/_rels/workbook.xml.rels',
    /<\/Relationships>/,
    listed
      .map(([, name], i) =>
        relationship(['cache' + i, 'pivotCacheDefinition', '/' + place(name).path]),
      )
      .join('') + '</Relationships>',
  );
  edit?.(files);
  return zipSync(files);
}
