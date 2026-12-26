import { dateTime } from '../core/date.js';
import type { XmlNode } from './reader/node.js';
import { appProperties as app, declaration, escapeText, decodeText } from './xml.js';

export interface DocumentProperties {
  creator?: string | undefined;
  lastModifiedBy?: string | undefined;
  title?: string | undefined;
  subject?: string | undefined;
  description?: string | undefined;
  keywords?: string | undefined;
  category?: string | undefined;
  language?: string | undefined;
  revision?: string | number | Date | undefined;
  contentStatus?: string | undefined;
  company?: string | undefined;
  manager?: string | undefined;
  created?: Date | undefined;
  modified?: Date | undefined;
  lastPrinted?: Date | undefined;
}

// Streaming workbooks do not start with the document workbook's empty labels.
export const streamLabels = Object.freeze({
  category: undefined,
  company: undefined,
  description: undefined,
  keywords: undefined,
  manager: undefined,
  subject: undefined,
  title: undefined,
});

// Document models and exports use a placeholder. Reading a workbook or
// inspecting its live fields must preserve the distinction between absent and empty.
export function documentAuthors(props: DocumentProperties) {
  // As in ExcelJS, any false value leaves the author unnamed.
  const author = (value: string | undefined) => value || 'Unknown';
  return { creator: author(props.creator), lastModifiedBy: author(props.lastModifiedBy) };
}

// Unlike a streaming writer, ExcelJS dates a document now in place of null.
export function documentDefaults(props: DocumentProperties): DocumentProperties {
  const date = (value: Date | undefined) => ((value as unknown) === null ? new Date() : value);
  return {
    ...documentAuthors(props),
    created: date(props.created),
    modified: date(props.modified),
  };
}

const core = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const dc = 'http://purl.org/dc/elements/1.1/';
const dcterms = 'http://purl.org/dc/terms/';
const xsi = 'http://www.w3.org/2001/XMLSchema-instance';
const vt = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';

const coreFields = [
  ['creator', 'dc:creator', dc],
  ['lastModifiedBy', 'cp:lastModifiedBy', core],
  ['title', 'dc:title', dc],
  ['subject', 'dc:subject', dc],
  ['description', 'dc:description', dc],
  ['keywords', 'cp:keywords', core],
  ['category', 'cp:category', core],
  ['language', 'dc:language', dc],
  ['contentStatus', 'cp:contentStatus', core],
] as const;
const dates = [
  ['created', 'dcterms:created', dcterms],
  ['modified', 'dcterms:modified', dcterms],
  ['lastPrinted', 'cp:lastPrinted', core],
] as const;
const appFields = [
  ['company', 'Company', app],
  ['manager', 'Manager', app],
] as const;

function field(tag: string, input: unknown): string {
  if (input === undefined) return '';
  // ExcelJS writes a number or a boolean as text and a list of keywords joined
  // with commas. It cannot write null.
  const value =
    Number.isFinite(input) ||
    typeof input === 'boolean' ||
    (Array.isArray(input) && input.every((item) => typeof item === 'string'))
      ? String(input)
      : input;
  if (typeof value !== 'string' || !value.isWellFormed())
    throw new TypeError('Invalid document property');
  return `<${tag}>${escapeText(value)}</${tag}>`;
}
// OOXML stores revision as text. ExcelJS reads ordinary revision numbers as
// integers, while its public model declaration also accepts Date.
export function copyRevision(value: DocumentProperties['revision']) {
  // ExcelJS writes no revision for null.
  if ((value as unknown) === null) return undefined;
  if (value === undefined || (typeof value === 'string' && value.isWellFormed())) return value;
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  const time = dateTime(value);
  if (time !== undefined && Number.isFinite(time)) return new Date(time);
  throw new TypeError('Invalid revision');
}
function readRevision(value: string | undefined) {
  if (value === undefined) return undefined;
  const number = Number(value);
  return Number.isSafeInteger(number) && String(number) === value ? number : value;
}

export function coreXml(props: DocumentProperties, defaults: DocumentProperties = props): string {
  const entries = coreFields.map(([key, tag]) =>
    field(tag, key === 'creator' || key === 'lastModifiedBy' ? defaults[key] : props[key]),
  );
  const revision = copyRevision(props.revision);
  if (revision !== undefined)
    entries.push(
      field('cp:revision', revision instanceof Date ? revision.toISOString() : String(revision)),
    );
  for (const [key, tag, uri] of dates) {
    const date = key === 'lastPrinted' ? props[key] : defaults[key];
    if (date == null) continue;
    if (!Number.isFinite(dateTime(date))) throw new RangeError('Invalid metadata date');
    const attr = uri === dcterms ? ' xsi:type="dcterms:W3CDTF"' : '';
    entries.push(`<${tag}${attr}>${Date.prototype.toISOString.call(date)}</${tag}>`);
  }
  return `${declaration}<cp:coreProperties xmlns:cp="${core}" xmlns:dc="${dc}" xmlns:dcterms="${dcterms}" xmlns:xsi="${xsi}">${entries.join('')}</cp:coreProperties>`;
}
export type AppProperties = DocumentProperties & { worksheets?: readonly { name: string }[] };
export function appXml(
  props: AppProperties,
  sheets = props.worksheets ?? [],
  version = '',
): string {
  const entries = appFields.map(([key, tag]) =>
    // ExcelJS always writes a company, empty for any false value.
    field(tag, key === 'company' ? props[key] || '' : props[key]),
  );
  const titles = sheets.map((sheet) => field('vt:lpstr', sheet.name)).join('');
  const groups =
    '<HeadingPairs><vt:vector size="2" baseType="variant">' +
    '<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>' +
    `<vt:variant><vt:i4>${sheets.length}</vt:i4></vt:variant></vt:vector></HeadingPairs>`;
  const names = `<TitlesOfParts><vt:vector size="${sheets.length}" baseType="lpstr">${titles}</vt:vector></TitlesOfParts>`;
  return `${declaration}<Properties xmlns="${app}" xmlns:vt="${vt}">${groups}${names}${entries.join('')}${version}</Properties>`;
}

function find(root: XmlNode | undefined, tag: string, uri: string): string | undefined {
  const local = tag.slice(tag.indexOf(':') + 1);
  const node = root?.children.find((item) => item.uri === uri && item.name === local);
  return node && decodeText(node.text);
}
export function readMetadata(
  coreNode: XmlNode | undefined,
  appNode: XmlNode | undefined,
): DocumentProperties {
  const out: DocumentProperties = { revision: readRevision(find(coreNode, 'cp:revision', core)) };
  for (const [key, tag, uri] of coreFields) out[key] = find(coreNode, tag, uri);
  for (const [key, tag, uri] of appFields) out[key] = find(appNode, tag, uri);
  for (const [key, tag, uri] of dates) {
    const value = new Date(find(coreNode, tag, uri) ?? '');
    out[key] = Number.isFinite(value.getTime()) ? value : undefined;
  }
  return out;
}
