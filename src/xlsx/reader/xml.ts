import { byteChunk } from '../../core/bytes.js';
import { readableInput, sourceChunks, type DocumentInput } from '../../platform/streams.js';
import sax from 'sax';
import { type Budget, invalid, XlsxReadError } from './budget.js';
import type { XmlNode, XmlTag } from './node.js';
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

// Only complete, unprefixed cells with fixed, distinct attribute names and
// short ASCII values. No entity, declaration, escape or nested markup can
// match. The worksheet decoder still validates coordinates, types and values.
const scalarCell =
  /(<c r="([A-Z]{1,3}\d{1,7})"(?: s="(\d{1,10})")?(?: t="([bns])")?>)<v>([0-9eE+.\-]{1,32})<\/v><\/c>/g;

/** Receives every element and text of a part in document order, after the checks here. */
export interface MarkupSink {
  open(tag: XmlTag, node: XmlNode, parent: XmlNode | undefined): void;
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
  const parser = sax.parser(true, { xmlns: true, strictEntities: true });
  const stack: XmlNode[] = [];
  let root: XmlNode | undefined;
  let childEnd: number | undefined;
  let cellBoundary: number | undefined;
  const attributes = new Set<string>();
  let start: number | undefined;
  const illegal = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/u;
  const fail = () => invalid('XML');
  function element(depth: number) {
    budget.take('maxElements');
    budget.check('maxDepth', depth);
  }
  function attribute(count: number, value: string) {
    budget.check('maxAttributes', count);
    budget.take('maxText', value.length);
  }
  function append(node: XmlNode, parent: XmlNode) {
    // The direct child of the part root identifies the section even for nested records.
    if (!consume?.(node, parent, stack[1] ?? node)) parent.children.push(node);
  }
  parser.onerror = (error) => {
    // sax 2 checks every unfinished token against 64 KiB after write().
    // Only attribute buffers inside a measured opening tag may grow past it.
    // A different diagnostic (including a changed sax message) fails closed.
    if (
      start !== undefined &&
      /^Max buffer length exceeded: attrib(Name|Value)\n/.test(error.message)
    ) {
      budget.check('maxTagLength', parser.position - start);
      parser.resume();
      return;
    }
    fail();
  };
  parser.ondoctype = fail;
  parser.onsgmldeclaration = fail;
  parser.onopentagstart = (tag) => {
    start = parser.position - tag.name.length - 2;
    element(stack.length + 1);
    attributes.clear();
  };
  parser.onattribute = (attr) => {
    if (attributes.has(attr.name) || illegal.test(attr.value)) fail();
    attributes.add(attr.name);
    attribute(attributes.size, attr.value);
  };
  parser.onopentag = (tag) => {
    if (!('local' in tag) || root || start === undefined) return fail();
    const uri = transitional(tag.uri);
    if (!stack.length && expected && (tag.local !== expected.name || uri !== expected.uri))
      invalid('PACKAGE');
    budget.check('maxTagLength', parser.position - start);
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
    // An unprefixed row proves which default namespace its unprefixed
    // children inherit, even when an ancestor has rebound it.
    if (
      stack.length === 3 &&
      tag.name === 'row' &&
      uri === spreadsheet &&
      stack[1]?.name === 'sheetData' &&
      stack[1].uri === spreadsheet &&
      stack[0]?.name === 'worksheet' &&
      stack[0].uri === spreadsheet
    )
      cellBoundary = parser.position;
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
    if (cellBoundary !== undefined) {
      if (stack.length === 3) cellBoundary = parser.position;
      else if (stack.length < 3) cellBoundary = undefined;
    }
    if (stack.length === 1) {
      childEnd = parser.position;
      if (parent?.name === 'styleSheet') {
        const section = styleSections.get(node);
        if (section) section.end = childEnd;
      }
    }
    if (!parent) root = node;
    else append(node, parent);
  };
  const decoder = new TextDecoder('utf-8', { fatal: true });
  let afterReturn = false;
  // The LF for a trailing CR is sent at once, so a following LF is a repeat.
  function lines(chunk: string): string {
    const repeat = afterReturn && chunk.startsWith('\n');
    if (chunk) afterReturn = chunk.endsWith('\r');
    return normalizeLines(repeat ? chunk.slice(1) : chunk);
  }
  // Strict sax 2 normalizes literal attribute whitespace itself.
  function feed(text: string) {
    if (!consume || sink || !text.includes('<c r="')) {
      parser.write(text);
      return;
    }
    let from = 0;
    for (const match of text.matchAll(scalarCell)) {
      if (from < match.index) parser.write(text.slice(from, match.index));
      from = match.index;
      // Only SAX can establish a boundary. Any intervening input, even
      // part of a comment, CDATA or a start tag, advances its position.
      // A complete cell leaves the parser in the same state for its sibling.
      if (cellBoundary !== parser.position) continue;
      const opening = match[1]!,
        ref = match[2]!,
        style = match[3],
        type = match[4],
        value = match[5]!;
      const attrs: XmlNode['attrs'] = Object.create(null);
      element(stack.length + 1);
      attribute(1, ref);
      attrs.r = ref;
      if (style) {
        attribute(2, style);
        attrs.s = style;
      }
      if (type) {
        attribute(style ? 3 : 2, type);
        attrs.t = type;
      }
      budget.check('maxTagLength', opening.length);
      element(stack.length + 2);
      budget.check('maxTagLength', 3); // <v>
      budget.take('maxText', value.length);
      const cell: XmlNode = { name: 'c', uri: spreadsheet, attrs, children: [], text: '' };
      append(
        { name: 'v', uri: spreadsheet, attrs: Object.create(null), children: [], text: value },
        cell,
      );
      append(cell, stack[2]!);
      from += match[0].length;
    }
    if (from < text.length) parser.write(text.slice(from));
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
