import type sax from 'sax';
import type {
  AttributeSlot,
  CellsSlot,
  CornerSlot,
  KeptSlot,
  KeptXml,
} from '../../core/preserved.js';
import { markupAttribute, markupText, transitional } from '../xml.js';
import { invalid, optional, type Budget } from './budget.js';
import type { XmlNode } from './node.js';
import { parseXml, type MarkupSink } from './xml.js';

const xmlNamespace = 'http://www.w3.org/XML/1998/namespace';
const reserved = new Set([xmlNamespace, 'http://www.w3.org/2000/xmlns/']);
export const compatibility = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
// All vocabularies in a workbook use such names. The parser also splits a name
// with several colons at the first one and drops the rest.
const rawName = /^(?:[A-Za-z_][\w.-]*:)?[A-Za-z_][\w.-]*$/;
const chunkLength = 65_536;

/** What a part means decides what is left out and what the writer fills in. */
export interface CaptureRules {
  /** Return a slot, null to leave the attribute out, or undefined to keep it as it is. */
  attribute?(
    attribute: sax.QualifiedAttribute,
    element: XmlNode,
  ): AttributeSlot | CellsSlot | null | undefined;
  /** Whether the text of an element is a formula. */
  formula?(node: XmlNode): boolean;
  /** An element that is left out or replaced includes everything inside. */
  element?(node: XmlNode, parent: XmlNode | undefined): 'omit' | 'replace' | undefined;
  replace?(node: XmlNode, prefix: string): CornerSlot;
  /** Receives an element with its text. */
  close?(node: XmlNode): void;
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
  // The text of an element that holds a formula, until it closes.
  #formula: string | undefined;

  constructor(
    private readonly budget: Budget,
    private readonly rules: CaptureRules,
    /** Attributes of the parent that keep their meaning only if the element has them too. */
    private readonly inherited: readonly sax.QualifiedAttribute[] = [],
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
    if (slot.slot === 'cells') this.budget.take('maxKeptBytes', slot.text.length);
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
    // A formula has no elements inside.
    const text = this.#formula;
    this.#formula = undefined;
    if (text) this.text(text);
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
    if (!this.#names.length)
      attributes.unshift(...this.inherited.filter(({ name }) => !(name in tag.attributes)));
    this.#names.push(tag.name);
    this.#add('<' + tag.name);
    const seen = new Set<string>();
    for (const attribute of attributes) this.#attribute(attribute, node, seen);
    this.#open = true;
    if (this.rules.formula?.(node)) this.#formula = '';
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
    if (this.#formula !== undefined) {
      this.#formula += text;
      return;
    }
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
    this.rules.close?.(node);
    const text = this.#formula;
    this.#formula = undefined;
    if (text) {
      this.#enter();
      this.#fill({ slot: 'cells', role: 'formula', text });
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

/** Reads each child of a root element by itself. One that cannot be kept is left out alone. */
export class ChildCaptures<Rules extends CaptureRules> implements MarkupSink {
  readonly found = new Map<XmlNode, { xml: KeptXml; rules: Rules }>();
  #inherited: sax.QualifiedAttribute[] = [];
  #depth = 0;
  #current: { capture: ElementCapture; rules: Rules } | undefined;

  constructor(
    private readonly budget: Budget,
    private readonly rules: () => Rules,
    /** Declarations that the writer repeats on its own root. */
    private readonly bound: ReadonlyMap<string, string>,
  ) {}

  #step(action: (capture: ElementCapture) => void): void {
    const capture = this.#current?.capture;
    if (!capture) return;
    const done = optional(() => {
      action(capture);
      return true;
    });
    if (!done) this.#current = undefined;
  }
  open(tag: sax.QualifiedTag, node: XmlNode, parent: XmlNode | undefined): void {
    const depth = this.#depth++;
    if (!depth) {
      this.#inherited = Object.values(tag.attributes).filter(
        ({ name, prefix, uri, value }) =>
          (prefix === 'xmlns' && this.bound.get(name) !== value) || uri === compatibility,
      );
      return;
    }
    if (depth === 1) {
      const rules = this.rules();
      const capture = new ElementCapture(this.budget, rules, this.#inherited);
      this.#current = { capture, rules };
    }
    this.#step((capture) => capture.open(tag, node, depth === 1 ? undefined : parent));
  }
  text(text: string): void {
    this.#step((capture) => capture.text(text));
  }
  close(node: XmlNode): void {
    this.#step((capture) => capture.close(node));
    if (--this.#depth !== 1 || !this.#current) return;
    const { capture, rules } = this.#current;
    this.found.set(node, { xml: capture.finish(), rules });
    this.#current = undefined;
  }
}
