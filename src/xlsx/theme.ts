import { Budget, invalid } from './reader/budget.js';
import { children, type XmlNode } from './reader/node.js';
import { parseXml } from './reader/xml.js';
import { declaration, decodeText, escapeAttribute, escapeText } from './xml.js';

const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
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

// Rebuild only standalone DrawingML. Namespace bindings, processing instructions
// and vendor extensions from a source document cannot introduce package links.
function render(node: XmlNode, root = false): string {
  if (node.uri !== drawing || !localName.test(node.name)) invalid('UNSUPPORTED');
  if (node.name === 'extLst') return '';
  const attrs = [root ? ` xmlns:a="${drawing}"` : ''];
  for (const [key, value] of Object.entries(node.attrs)) {
    if (key === 'xmlns' || key.startsWith('xmlns:')) continue;
    if (!localName.test(key)) invalid('UNSUPPORTED');
    attrs.push(` ${key}="${escapeAttribute(decodeText(value))}"`);
  }
  const start = `<a:${node.name}${attrs.join('')}`;
  if (node.children.length && node.text.trim()) invalid('UNSUPPORTED');
  let content = node.children.length
    ? node.children.map((child) => render(child)).join('')
    : escapeText(decodeText(node.text));
  if (root) content += familyExtension(node);
  return content ? `${start}>${content}</a:${node.name}>` : start + '/>';
}

export function themeXml(root: XmlNode, budget: Budget): string {
  if (root.name !== 'theme' || root.uri !== drawing) invalid('PACKAGE');
  const elements = children(root, 'themeElements');
  if (elements.length !== 1) invalid();
  for (const name of ['clrScheme', 'fontScheme', 'fmtScheme'])
    if (children(elements[0]!, name).length !== 1) invalid();
  const xml = declaration + render(root, true);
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
