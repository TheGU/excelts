import type sax from 'sax';
import type { AttributeSlot, CornerSlot, KeptSlot, KeptXml } from '../../core/preserved.js';
import { markupAttribute, markupText, transitional } from '../xml.js';
import { invalid, type Budget } from './budget.js';
import type { XmlNode } from './node.js';
import { parseXml, type MarkupSink } from './xml.js';

const xmlNamespace = 'http://www.w3.org/XML/1998/namespace';
const reserved = new Set([xmlNamespace, 'http://www.w3.org/2000/xmlns/']);
// All vocabularies in a workbook use such names. The parser also splits a name
// with several colons at the first one and drops the rest.
const rawName = /^(?:[A-Za-z_][\w.-]*:)?[A-Za-z_][\w.-]*$/;
const chunkLength = 65_536;

/** What a part means decides what is left out and what the writer fills in. */
export interface CaptureRules {
  /** Return a slot, null to leave the attribute out, or undefined to keep it as it is. */
  attribute?(attribute: sax.QualifiedAttribute, element: XmlNode): AttributeSlot | null | undefined;
  /** An element that is left out or replaced includes everything inside. */
  element?(node: XmlNode, parent: XmlNode | undefined): 'omit' | 'replace' | undefined;
  replace?(node: XmlNode, prefix: string): CornerSlot;
}

// The parser looks prefixes up in an object. An undeclared one such as
// "constructor" finds a function there. Strict names have other values too.
function checkName(name: string, uri: unknown): void {
  if (!rawName.test(name) || typeof uri !== 'string' || transitional(uri) !== uri)
    invalid('UNSUPPORTED');
}

/** Writes one element again while the parser reads it. Every name, value and text comes
 * from the parser and is escaped here, so no markup of the file passes through as text. */
class ElementCapture implements MarkupSink {
  readonly #xml: (string | KeptSlot)[] = [];
  readonly #names: string[] = [];
  #pieces: string[] = [];
  #length = 0;
  // The last start tag still lacks its closing bracket.
  #open = false;
  #skipped = 0;
  #replaced: string | undefined;

  constructor(
    private readonly budget: Budget,
    private readonly rules: CaptureRules,
    /** Attributes that the element has from the place it is taken from. */
    private readonly inherited: ReadonlyMap<string, string> = new Map(),
  ) {}

  #flush(): void {
    if (!this.#length) return;
    this.budget.take('maxKeptBytes', this.#length);
    this.#xml.push(this.#pieces.join(''));
    this.#pieces = [];
    this.#length = 0;
  }
  #add(text: string): void {
    this.#pieces.push(text);
    this.#length += text.length;
    if (this.#length >= chunkLength) this.#flush();
  }
  #fill(slot: KeptSlot): void {
    this.#flush();
    this.#xml.push(slot);
  }
  #enter(): void {
    if (this.#open) this.#add('>');
    this.#open = false;
  }

  open(tag: sax.QualifiedTag, node: XmlNode, parent: XmlNode | undefined): void {
    if (this.#skipped) {
      this.#skipped++;
      return;
    }
    checkName(tag.name, tag.uri);
    const attributes = Object.values(tag.attributes);
    const action = this.rules.element?.(node, parent);
    if (action) {
      // The writer declares no namespace on an element of its own.
      if (action === 'replace' && attributes.length) invalid('UNSUPPORTED');
      this.#replaced = action === 'replace' ? tag.prefix : undefined;
      this.#skipped = 1;
      return;
    }
    this.#enter();
    const first = !this.#names.length;
    this.#names.push(tag.name);
    this.#add('<' + tag.name);
    if (first)
      for (const [name, value] of this.inherited)
        if (!Object.hasOwn(tag.attributes, name)) this.#add(` ${name}="${markupAttribute(value)}"`);
    const seen = new Set<string>();
    for (const attribute of attributes) this.#attribute(attribute, node, seen);
    this.#open = true;
  }
  #attribute(attribute: sax.QualifiedAttribute, node: XmlNode, seen: Set<string>): void {
    const { name, value, prefix, local, uri } = attribute;
    checkName(name, uri);
    if (prefix === 'xmlns') {
      // This prefix has its meaning everywhere.
      if (local === 'xml') return;
      if (local === 'xmlns' || reserved.has(value) || (local && !value)) invalid('UNSUPPORTED');
    } else {
      // Two prefixes of one namespace can name the same attribute twice.
      const key = uri + ' ' + local;
      if (uri && seen.has(key)) invalid('UNSUPPORTED');
      seen.add(key);
      const slot = this.rules.attribute?.(attribute, node);
      if (slot === null) return;
      if (slot) return this.#fill(slot);
    }
    this.#add(` ${name}="${markupAttribute(value)}"`);
  }
  text(text: string): void {
    if (this.#skipped || !text) return;
    this.#enter();
    this.#add(markupText(text));
  }
  close(node: XmlNode): void {
    if (this.#skipped) {
      if (--this.#skipped || this.#replaced === undefined) return;
      this.#enter();
      this.#fill(this.rules.replace?.(node, this.#replaced) ?? invalid('UNSUPPORTED'));
      return;
    }
    const name = this.#names.pop()!;
    this.#add(this.#open ? '/>' : `</${name}>`);
    this.#open = false;
  }
  finish(): KeptXml {
    this.#flush();
    return this.#xml;
  }
}

/** Reads a whole part. The rules can reject it with an XlsxReadError. */
export function captureXml(bytes: Uint8Array, budget: Budget, rules: CaptureRules): KeptXml {
  const capture = new ElementCapture(budget, rules);
  // The rules see every element when it opens. Only a replaced one needs its content.
  parseXml(bytes, budget, rules.replace ? undefined : () => true, capture);
  return capture.finish();
}
