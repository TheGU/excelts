import sax from 'sax';
import { type Budget, invalid, XlsxReadError } from './budget.js';
import type { XmlNode } from './node.js';
import { officeRels } from '../xml.js';

type OnClose = (node: XmlNode, parent: XmlNode, section: XmlNode) => boolean;

// A consumer can discard completed cell, row and shared string subtrees immediately.
export function parseXml(bytes: Uint8Array, budget: Budget, consume?: OnClose): XmlNode {
  const options = { xmlns: true, strictEntities: true };
  const parser = sax.parser(true, options);
  const stack: XmlNode[] = [];
  let root: XmlNode | undefined;
  const attributes = new Set<string>();
  let start: number | undefined;
  const illegal = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/u;
  const fail = () => invalid('XML');
  parser.onerror = fail;
  parser.ondoctype = fail;
  parser.onsgmldeclaration = fail;
  parser.onopentagstart = (tag) => {
    start = parser.position - tag.name.length - 2;
    budget.take('maxElements');
    budget.check('maxDepth', stack.length + 1);
    attributes.clear();
  };
  parser.onattribute = (attr) => {
    if (attributes.has(attr.name) || illegal.test(attr.value)) fail();
    attributes.add(attr.name);
    budget.check('maxAttributes', attributes.size);
    budget.take('maxText', attr.value.length);
  };
  parser.onopentag = (tag) => {
    if (!('local' in tag) || root || start === undefined) return fail();
    budget.check('maxTagLength', parser.position - start);
    start = undefined;
    const attrs: Record<string, string> = Object.create(null);
    for (const attr of Object.values(tag.attributes)) {
      if (attr.prefix === 'r' && attr.uri !== officeRels) fail();
      const key =
        attr.uri === officeRels
          ? 'r:' + attr.local
          : attr.uri === 'urn:schemas-microsoft-com:office:office'
            ? 'o:' + attr.local
            : attr.name;
      if (Object.hasOwn(attrs, key)) fail();
      attrs[key] = attr.value;
    }
    stack.push({ name: tag.local, uri: tag.uri, attrs, children: [], text: '' });
  };
  parser.ontext = parser.oncdata = (text) => {
    if (illegal.test(text)) fail();
    budget.take('maxText', text.length);
    const node = stack.at(-1);
    if (node) node.text += text;
    else if (text.trim()) fail();
  };
  parser.onclosetag = () => {
    const node = stack.pop()!;
    const parent = stack.at(-1);
    if (!parent) root = node;
    // The direct child of the part root identifies the section even for nested records.
    else if (!consume?.(node, parent, stack[1] ?? node)) parent.children.push(node);
  };
  const decoder = new TextDecoder('utf-8', { fatal: true });
  try {
    for (let i = 0; i < bytes.length; i += 4096) {
      budget.checkpoint();
      const chunk = decoder.decode(bytes.subarray(i, i + 4096), { stream: true });
      if (illegal.test(chunk)) fail();
      parser.write(chunk);
      if (start !== undefined) budget.check('maxTagLength', parser.position - start);
    }
    parser.write(decoder.decode()).close();
  } catch (error) {
    if (error instanceof XlsxReadError) throw error;
    fail();
  }
  return root ?? fail();
}
