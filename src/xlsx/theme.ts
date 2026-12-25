import { fontScheme, formatLists } from './office-theme.js';
import { Budget, invalid, optional } from './reader/budget.js';
import { child, children, type XmlNode } from './reader/node.js';
import { parseXml } from './reader/xml.js';
import {
  declaration,
  decodeText,
  drawingMain as drawing,
  escapeAttribute,
  escapeText,
} from './xml.js';

const localName = /^[A-Za-z_][A-Za-z0-9_.-]*$/;
export const themeContentType = 'application/vnd.openxmlformats-officedocument.theme+xml';

const familyNamespace = 'http://schemas.microsoft.com/office/thememl/2012/main';
const familyUri = '{05A4C25C-085E-4340-85A3-A5531E510DB2}';
const guid = /^\{[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/i;

// Optional metadata must be unambiguous. Reconstruct only the recognized
// fields, never the source XML, namespace bindings or relationship attributes.
function familyExtension(root: XmlNode): string {
  const lists = children(root, 'extLst');
  if (lists.length !== 1) return '';
  const records = children(lists[0]!, 'ext').filter(
    (item) => item.attrs.uri?.toUpperCase() === familyUri,
  );
  if (records.length !== 1) return '';
  const record = records[0]!;
  const family = record.children[0];
  if (
    record.children.length !== 1 ||
    record.text.trim() ||
    !family ||
    family.uri !== familyNamespace ||
    family.name !== 'themeFamily' ||
    family.children.length ||
    family.text.trim()
  )
    return '';
  const { name, id, vid } = family.attrs;
  if (!name || !id || !vid || !guid.test(id) || !guid.test(vid)) return '';
  const label = decodeText(name);
  if (!label.isWellFormed()) return '';
  return `<a:extLst><a:ext uri="${familyUri}"><thm15:themeFamily xmlns:thm15="${familyNamespace}" name="${escapeAttribute(label)}" id="${id}" vid="${vid}"/></a:ext></a:extLst>`;
}

// A Strict theme writes 110% where Transitional files count thousandths of a
// percent. Every other attribute with such a value is a name.
function attributeValue(key: string, value: string): string {
  if (key === 'name' || key === 'typeface' || !/^-?\d+(?:\.\d+)?%$/.test(value)) return value;
  return String(Math.round(parseFloat(value) * 1000));
}

// Rebuild only standalone DrawingML. Namespace bindings, processing instructions
// and vendor extensions from a source document cannot introduce package links.
// An import also drops vendor attributes, but never one that names a relationship.
function element(node: XmlNode, content: string, imported: boolean, root = false): string {
  if (node.uri !== drawing || !localName.test(node.name)) invalid('UNSUPPORTED');
  const attrs = [root ? ` xmlns:a="${drawing}"` : ''];
  for (const [key, value] of Object.entries(node.attrs)) {
    if (key === 'xmlns' || key.startsWith('xmlns:')) continue;
    if (localName.test(key))
      attrs.push(` ${key}="${escapeAttribute(attributeValue(key, decodeText(value)))}"`);
    else if (!imported || key.startsWith('r:')) invalid('UNSUPPORTED');
  }
  const start = `<a:${node.name}${attrs.join('')}`;
  return content ? `${start}>${content}</a:${node.name}>` : start + '/>';
}

function render(node: XmlNode, imported: boolean): string {
  if (node.uri === drawing && node.name === 'extLst') return '';
  if (node.children.length && node.text.trim()) invalid('UNSUPPORTED');
  const content = node.children.length
    ? node.children.map((item) => render(item, imported)).join('')
    : escapeText(decodeText(node.text));
  return element(node, content, imported);
}

// Cells refer to the colors of a theme. A picture fill or vendor markup beside
// them must not discard those, so each other piece falls back by itself.
function importedElements(node: XmlNode): string {
  const piece = (source: XmlNode | undefined, fallback: string) =>
    (source && optional(() => render(source, true))) ?? fallback;
  const formats = child(node, 'fmtScheme');
  const lists = Object.entries(formatLists)
    .map(([name, fallback]) => piece(formats && child(formats, name), fallback))
    .join('');
  return [
    '<a:themeElements>',
    render(child(node, 'clrScheme') ?? invalid(), true),
    piece(child(node, 'fontScheme'), fontScheme),
    (formats && optional(() => element(formats, lists, true))) ??
      `<a:fmtScheme name="Office">${lists}</a:fmtScheme>`,
    '</a:themeElements>',
  ].join('');
}

/** Rebuild a theme. An import replaces unsupported pieces, while an assigned model must be complete. */
export function themeXml(root: XmlNode, budget: Budget, imported = false): string {
  if (root.name !== 'theme' || root.uri !== drawing) invalid('PACKAGE');
  const elements = children(root, 'themeElements');
  if (elements.length !== 1) invalid();
  for (const name of imported ? ['clrScheme'] : ['clrScheme', 'fontScheme', 'fmtScheme'])
    if (children(elements[0]!, name).length !== 1) invalid();
  if (root.text.trim() && !imported) invalid('UNSUPPORTED');
  const content = root.children.map((node) => {
    if (!imported) return render(node, false);
    return node === elements[0]
      ? importedElements(node)
      : (optional(() => render(node, true)) ?? '');
  });
  const xml = declaration + element(root, content.join('') + familyExtension(root), imported, true);
  budget.check('maxThemeBytes', new TextEncoder().encode(xml).byteLength);
  return xml;
}

export function modelTheme(
  themes: Record<string, string> | readonly string[],
): { theme1: string } | undefined {
  let xml: unknown;
  if (Array.isArray(themes)) {
    if (themes.length > 1 || Object.keys(themes).length !== themes.length)
      throw new TypeError('Expected at most one theme document');
    if (!themes.length) return undefined;
    // The workbook relationship always targets theme1.xml, even for list input.
    xml = themes[0];
  } else if (themes && typeof themes === 'object' && !Object.keys(themes).length) {
    return undefined;
  } else if (
    themes &&
    typeof themes === 'object' &&
    'theme1' in themes &&
    Object.hasOwn(themes, 'theme1') &&
    Object.keys(themes).length === 1
  ) {
    xml = themes.theme1;
  }
  if (typeof xml !== 'string') throw new TypeError('Expected a single theme1 document');
  const budget = new Budget();
  budget.check('maxThemeBytes', xml.length);
  if (!xml.isWellFormed()) invalid('XML');
  const bytes = new TextEncoder().encode(xml);
  budget.check('maxThemeBytes', bytes.length);
  return { theme1: themeXml(parseXml(bytes, budget), budget) };
}
