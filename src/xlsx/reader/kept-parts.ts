import type sax from 'sax';
import {
  drawingKinds,
  drawnCopies,
  keptKinds,
  type AttributeSlot,
  type KeptKind,
  type KeptPart,
  type KeptRelationship,
} from '../../core/preserved.js';
import { isImageExtension } from '../../core/image.js';
import { drawnDiagram, embeddedWorkbook, keptFacts } from '../kept-kinds.js';
import { drawingMain, officeRels } from '../xml.js';
import { invalid, optionalPart, type Budget } from './budget.js';
import { captureXml, type CaptureRules } from './capture.js';
import type { XmlNode } from './node.js';
import type { Package, Relationships } from './package.js';

// Other objects, such as slicers and web extensions, need parts that are left out.
const graphics = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/chart',
  'http://schemas.microsoft.com/office/drawing/2014/chartex',
  'http://schemas.openxmlformats.org/drawingml/2006/diagram',
]);

/** Notes what markup refers to, and refuses objects that need more than what is kept. */
export class ReferenceRules implements CaptureRules {
  readonly references = new Set<string>();

  attribute(attribute: sax.QualifiedAttribute, element: XmlNode): AttributeSlot | null | undefined {
    const { name, uri, value } = attribute;
    // An empty ID is the default of a picture and names no relationship.
    if (uri !== officeRels || !value) return undefined;
    // The printer settings of a chart depend on one computer.
    if (element.name === 'pageSetup' && element.uri === keptFacts.chart.markup?.uri) return null;
    this.references.add(value);
    return this.reference(name, value);
  }
  /** What stands for an ID. A part keeps its own IDs, and a drawing numbers them again. */
  protected reference(_attribute: string, _id: string): AttributeSlot | undefined {
    return undefined;
  }
  element(node: XmlNode, _parent: XmlNode | undefined): 'omit' | 'replace' | undefined {
    // A form control or an embedded object behind the shape.
    if (node.name === 'compatExt') invalid('UNSUPPORTED');
    if (node.name === 'graphicData' && node.uri === drawingMain && !graphics.has(node.attrs.uri!))
      invalid('UNSUPPORTED');
    return undefined;
  }
}

const isKeptKind = (kind: string): kind is KeptKind => Object.hasOwn(keptKinds, kind);

/** The data of SmartArt also refers to a part of the drawing around it. */
class DiagramRules extends ReferenceRules {
  override attribute(attribute: sax.QualifiedAttribute, element: XmlNode) {
    const { name, value } = attribute;
    if (name === 'relId' && element.name === 'dataModelExt' && element.uri === drawnDiagram)
      return { slot: 'relationship', attribute: name, id: value } as const;
    return super.attribute(attribute, element);
  }
}

/** Follows relationships to the parts below kept content. Every method throws if one of the
 * needed parts is missing, malformed or of a kind that is not kept. */
export class KeptParts {
  // A part that is being read, or that failed, has no value.
  readonly #parts = new Map<string, KeptPart | undefined>();

  constructor(
    private readonly pkg: Package,
    private readonly budget: Budget,
    private readonly imageIds: ReadonlyMap<string, number>,
  ) {}

  /** The relationships of a drawing with these IDs, and those that the parts below add. */
  drawing(ids: Iterable<string>, rels: Relationships): KeptRelationship[] {
    const found = Array.from(ids, (id) => this.#relationship(id, rels, drawingKinds, 1));
    const known = new Set(found.map(({ id }) => id));
    const copies = found.flatMap(({ target }) => ('kind' in target ? drawnCopies(target) : []));
    for (const id of new Set(copies))
      if (rels.get(id)?.kind !== 'diagramDrawing') invalid('PACKAGE');
      else if (!known.has(id)) found.push(this.#relationship(id, rels, drawingKinds, 1));
    return found;
  }
  #relationship(
    id: string,
    rels: Relationships,
    kinds: readonly string[],
    depth: number,
  ): KeptRelationship {
    const { kind, target, external = false } = rels.get(id) ?? invalid('PACKAGE');
    if (!kinds.includes(kind)) invalid('UNSUPPORTED');
    if (kind === 'hyperlink') {
      // Any other target would name a part of the old package.
      if (!external && !target.startsWith('#')) invalid('UNSUPPORTED');
      return { id, target: { link: target, external } };
    }
    const imageId = kind === 'image' ? this.imageIds.get(target) : undefined;
    if (imageId !== undefined) return { id, target: { imageId } };
    return { id, target: this.#part(target, isKeptKind(kind) ? kind : invalid(), depth) };
  }

  #part(path: string, kind: KeptKind, depth: number): KeptPart {
    const key = kind + ' ' + path;
    const known = this.#parts.get(key);
    if (known) return known;
    // Also ends a cycle of parts that refer to each other.
    if (this.#parts.has(key)) invalid('PACKAGE');
    this.#parts.set(key, undefined);
    this.budget.check('maxDepth', depth);
    this.budget.take('maxKeptParts');
    const bytes = this.pkg.bytes(path);
    if (!bytes?.length) return invalid('PACKAGE');
    const part = keptFacts[kind].markup
      ? this.#markup(path, kind, bytes, depth)
      : this.#bytes(path, kind, bytes);
    // The writer fills in SmartArt data for one object only.
    if (kind === 'diagramData') this.#parts.delete(key);
    else this.#parts.set(key, part);
    return part;
  }
  #bytes(path: string, kind: KeptKind, content: Uint8Array): KeptPart {
    const extension = path.slice(path.lastIndexOf('.') + 1);
    if (kind === 'image' ? !isImageExtension(extension) : extension !== embeddedWorkbook.extension)
      invalid('UNSUPPORTED');
    this.budget.take('maxKeptBytes', content.length);
    return { kind, content, extension, relationships: [] };
  }
  #markup(path: string, kind: KeptKind, bytes: Uint8Array, depth: number): KeptPart {
    const { uri, root } = keptFacts[kind].markup ?? invalid();
    const rules = kind === 'diagramData' ? new DiagramRules() : new ReferenceRules();
    const content = captureXml(bytes, this.budget, {
      attribute: (attribute, element) => rules.attribute(attribute, element),
      element(node, parent) {
        if (!parent && (node.name !== root || node.uri !== uri)) invalid('PACKAGE');
        return rules.element(node, parent);
      },
    });
    const rels = this.pkg.keptRelationships(path) ?? invalid('PACKAGE');
    return { kind, content, relationships: this.#below(kind, rels, rules.references, depth + 1) };
  }
  #below(kind: KeptKind, rels: Relationships, needed: ReadonlySet<string>, depth: number) {
    for (const id of needed) if (!rels.has(id)) invalid('PACKAGE');
    const found: KeptRelationship[] = [];
    for (const id of rels.keys()) {
      const read = () => this.#relationship(id, rels, keptKinds[kind], depth);
      // Chart styles are not named in the chart, which works without them.
      const item = needed.has(id) ? read() : optionalPart(read);
      if (item) found.push(item);
    }
    return found;
  }
}
