import { byteChunk } from '../../core/bytes.js';
import { readableInput, sourceChunks, type DocumentInput } from '../../platform/streams.js';
import sax from 'sax';
import { type Budget, invalid, XlsxReadError } from './budget.js';
import type { XmlNode } from './node.js';
import { officeRels, spreadsheet, transitional } from '../xml.js';

// An XML processor sees every literal CRLF or CR as one LF (section 2.11).
// SAX leaves this to its caller.
export function normalizeLines(text: string): string {
  return text.replace(/\r\n?/g, '\n');
}

// Only the two appendable stylesheet sections need source positions. They
// count UTF-16 units in the decoded text after line ending normalization.
const styleSections = new WeakMap<
  XmlNode,
  { namespace: string; start: number; openEnd: number; end: number }
>();
export function styleSection(node: XmlNode) {
  return styleSections.get(node);
}

type OnClose = (node: XmlNode, parent: XmlNode, section: XmlNode) => boolean;

/** Receives every element and text of a part in document order, after the checks here. */
export interface MarkupSink {
  open(tag: sax.QualifiedTag, node: XmlNode, parent: XmlNode | undefined): void;
  text(text: string): void;
  close(node: XmlNode): void;
}

// A consumer can discard completed cell, row and shared string subtrees immediately.
export function xmlDecoder(
  budget: Budget,
  consume?: OnClose,
  expected?: { name: string; uri: string },
  sink?: MarkupSink,
) {
  const options = { xmlns: true, strictEntities: true };
  // The parser fails at the first check of its buffers after an attribute of
  // 64 KiB. Postpone the check inside a tag, where maxTagLength applies instead.
  const parser: sax.SAXParser & { bufferCheckPosition?: number } = sax.parser(true, options);
  const stack: XmlNode[] = [];
  let root: XmlNode | undefined;
  let childEnd: number | undefined;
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
    parser.bufferCheckPosition = Infinity;
  };
  parser.onattribute = (attr) => {
    if (attributes.has(attr.name) || illegal.test(attr.value)) fail();
    attributes.add(attr.name);
    budget.check('maxAttributes', attributes.size);
    budget.take('maxText', attr.value.length);
  };
  parser.onopentag = (tag) => {
    if (!('local' in tag) || root || start === undefined) return fail();
    const uri = transitional(tag.uri);
    if (!stack.length && expected && (tag.local !== expected.name || uri !== expected.uri))
      invalid('PACKAGE');
    budget.check('maxTagLength', parser.position - start);
    parser.bufferCheckPosition = parser.position;
    const attrs: Record<string, string> = Object.create(null);
    for (const attr of Object.values(tag.attributes)) {
      const office = transitional(attr.uri) === officeRels;
      if (attr.prefix === 'r' && !office) fail();
      const key = office
        ? 'r:' + attr.local
        : attr.uri === 'urn:schemas-microsoft-com:office:office'
          ? 'o:' + attr.local
          : attr.name;
      if (Object.hasOwn(attrs, key)) fail();
      attrs[key] = attr.value;
    }
    const node: XmlNode = { name: tag.local, uri, attrs, children: [], text: '' };
    if (
      stack.length === 1 &&
      stack[0]?.name === 'styleSheet' &&
      uri === spreadsheet &&
      (tag.local === 'numFmts' || tag.local === 'dxfs')
    )
      styleSections.set(node, { namespace: tag.uri, start, openEnd: parser.position, end: 0 });
    start = undefined;
    sink?.open(tag, node, stack.at(-1));
    stack.push(node);
  };
  parser.ontext = parser.oncdata = (text) => {
    if (illegal.test(text)) fail();
    budget.take('maxText', text.length);
    const node = stack.at(-1);
    if (node) {
      node.text += text;
      sink?.text(text);
    } else if (text.trim()) fail();
  };
  parser.onclosetag = () => {
    const node = stack.pop()!;
    sink?.close(node);
    const parent = stack.at(-1);
    if (stack.length === 1) {
      childEnd = parser.position;
      if (parent?.name === 'styleSheet') {
        const section = styleSections.get(node);
        if (section) section.end = childEnd;
      }
    }
    if (!parent) root = node;
    // The direct child of the part root identifies the section even for nested records.
    else if (!consume?.(node, parent, stack[1] ?? node)) parent.children.push(node);
  };
  const decoder = new TextDecoder('utf-8', { fatal: true });
  let afterReturn = false;
  // The LF for a trailing CR is sent at once, so a following LF is a repeat.
  function lines(chunk: string): string {
    const repeat = afterReturn && chunk.startsWith('\n');
    if (chunk) afterReturn = chunk.endsWith('\r');
    return normalizeLines(repeat ? chunk.slice(1) : chunk);
  }
  // Literal whitespace in an attribute is a space, unlike a character
  // reference (section 3.3.3). Between attributes the change has no effect.
  function feed(text: string) {
    let from = 0;
    for (const { index } of text.matchAll(/[\t\n]/g)) {
      parser.write(text.slice(from, index));
      from = index;
      if (start === undefined) continue;
      parser.write(' ');
      from++;
    }
    parser.write(text.slice(from));
  }
  // The parser reports its own errors through fail(). Any other error comes
  // from a consumer that rejected the content of a well-formed record.
  function parse(step: () => void) {
    try {
      step();
    } catch (error) {
      if (error instanceof XlsxReadError) throw error;
      invalid();
    }
  }
  return {
    // The fragment writer can release a decoder only after a real child
    // close, never a greater-than sign inside text, an attribute or CDATA.
    get atChildBoundary() {
      return stack.length === 1 && childEnd === parser.position;
    },
    checkFragment() {
      // A caller-supplied fragment must neither close the synthetic root nor
      // inject text between rows. Flush text without closing incomplete tags.
      if (root) fail();
      if (stack.length === 1) parser.flush();
      const wrapper = stack[0];
      if (wrapper?.text.trim()) fail();
      if (wrapper) wrapper.text = '';
    },
    write(bytes: Uint8Array) {
      budget.checkpoint();
      let chunk: string;
      try {
        chunk = decoder.decode(bytes, { stream: true });
      } catch {
        return fail();
      }
      if (illegal.test(chunk)) fail();
      budget.run(() => parse(() => feed(lines(chunk))));
      if (start !== undefined) budget.check('maxTagLength', parser.position - start);
    },
    finish(): XmlNode {
      budget.checkpoint();
      let chunk: string;
      try {
        chunk = decoder.decode();
      } catch {
        return fail();
      }
      parse(() => {
        feed(lines(chunk));
        parser.close();
      });
      return root ?? fail();
    },
  };
}

export function parseXml(
  bytes: Uint8Array,
  budget: Budget,
  consume?: OnClose,
  sink?: MarkupSink,
): XmlNode {
  const decoder = xmlDecoder(budget, consume, undefined, sink);
  for (let i = 0; i < bytes.length; i += 4096) decoder.write(bytes.subarray(i, i + 4096));
  return decoder.finish();
}

export async function* xmlEvents<T>(
  source: AsyncIterable<Uint8Array>,
  budget: Budget,
  rootName: string,
  uri: string,
  consume: (emit: (event: T) => void) => OnClose,
) {
  let events: T[] = [];
  const decoder = xmlDecoder(
    budget,
    consume((event) => events.push(event)),
    { name: rootName, uri },
  );
  for await (const bytes of source) {
    for (let i = 0; i < bytes.length; i += 4096) {
      decoder.write(bytes.subarray(i, i + 4096));
      if (events.length) {
        yield events;
        events = [];
      }
    }
  }
  const root = decoder.finish();
  if (root.name !== rootName || root.uri !== uri) invalid('PACKAGE');
  if (events.length) yield events;
}

// Uncompressed XML supplied outside the package reader. Charge each block
// once in all three byte budgets before it reaches the XML decoder.
export async function* partBytes(source: DocumentInput<Uint8Array | string>, budget: Budget) {
  budget.checkpoint();
  const encoder = new TextEncoder();
  let high = '';
  function charge(bytes: Uint8Array) {
    budget.take('maxInputBytes', bytes.length);
    budget.take('maxEntryBytes', bytes.length);
    budget.take('maxExpandedBytes', bytes.length);
    return bytes;
  }
  for await (const chunk of sourceChunks(readableInput(source), (iterator) =>
    budget.next(iterator),
  )) {
    budget.checkpoint();
    if (typeof chunk !== 'string') {
      const bytes = byteChunk(chunk);
      if (!bytes) throw new TypeError('Expected XML bytes or text');
      if (high && bytes.length) invalid('XML');
      yield charge(bytes);
      continue;
    }
    // TextEncoder replaces unpaired surrogates. Carry a trailing high
    // surrogate across both internal blocks and adjacent text chunks.
    for (let i = 0; i < chunk.length; i += 4096) {
      budget.checkpoint();
      let text = high + chunk.slice(i, i + 4096);
      const last = text.charCodeAt(text.length - 1);
      high = last >= 0xd800 && last <= 0xdbff ? text.slice(-1) : '';
      if (high) text = text.slice(0, -1);
      if (!text.isWellFormed()) invalid('XML');
      if (text) yield charge(encoder.encode(text));
    }
  }
  budget.checkpoint();
  if (high) invalid('XML');
}
