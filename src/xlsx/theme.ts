import { Budget, invalid } from './reader/budget.js';
import { children, type XmlNode } from './reader/node.js';
import { parseXml } from './reader/xml.js';
import { declaration, decodeText, escapeAttribute, escapeText } from './xml.js';

const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const localName = /^[A-Za-z_][A-Za-z0-9_.-]*$/;
export const themeContentType = 'application/vnd.openxmlformats-officedocument.theme+xml';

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
  const content = node.children.length
    ? node.children.map((child) => render(child)).join('')
    : escapeText(decodeText(node.text));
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

export function modelTheme(themes: Record<string, string>): { theme1: string } {
  if (
    !themes ||
    typeof themes !== 'object' ||
    Object.keys(themes).length !== 1 ||
    !Object.hasOwn(themes, 'theme1') ||
    typeof themes.theme1 !== 'string'
  )
    throw new TypeError('Expected a single theme1 document');
  const budget = new Budget();
  budget.check('maxThemeBytes', themes.theme1.length);
  if (!themes.theme1.isWellFormed()) invalid('XML');
  const bytes = new TextEncoder().encode(themes.theme1);
  budget.check('maxThemeBytes', bytes.length);
  return { theme1: themeXml(parseXml(bytes, budget), budget) };
}
