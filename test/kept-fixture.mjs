import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook } from 'excelts';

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

/** Put a drawing on the first sheet of a small workbook.
 * Parts are named by kind and number, such as `chart1`, or by their path below xl/. */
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
  const place = (name) => {
    const [, kind, number] = /^([a-z]+)(\d+)$/i.exec(name) ?? [];
    return kinds[kind]
      ? { path: `xl/${kinds[kind][0]}${number}.xml`, kind }
      : { path: 'xl/' + name };
  };
  const target = (name) => '/' + place(name).path;
  const known = (records) =>
    records.map(([id, kind, name, mode]) => [
      id,
      kind,
      name in parts || name in below ? target(name) : name,
      mode,
    ]);
  let types = '';
  const put = (path, content) => {
    files[path] = typeof content === 'string' ? strToU8(content) : content;
  };
  put('xl/drawings/drawing1.xml', `<${tag} ${root}>${anchors}</${tag}>`);
  put('xl/drawings/_rels/drawing1.xml.rels', rels(known(links)));
  for (const [name, content] of Object.entries(parts)) {
    const { path, kind } = place(name);
    put(path, content);
    if (kind) types += `<Override PartName="/${path}" ContentType="${kinds[kind][1]}"/>`;
    if (path.endsWith('.xlsx'))
      types += `<Override PartName="/${path}" ContentType="${type}spreadsheetml.sheet"/>`;
  }
  for (const [name, records] of Object.entries(below)) {
    const { path } = place(name);
    put(path.replace(/([^/]+)$/, '_rels/$1.rels'), rels(known(records)));
  }
  put(
    '[Content_Types].xml',
    strFromU8(files['[Content_Types].xml']).replace('</Types>', types + '</Types>'),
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
