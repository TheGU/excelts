import {
  drawingKinds,
  drawnCopies,
  keptKinds,
  pivotCache,
  type KeptKind,
  type KeptPart,
  type KeptRelationship,
} from '../../core/preserved.js';
import type { LoadedChartOptions } from '../../core/chart-options.js';
import { isImageExtension } from '../../core/image.js';
import { embeddedWorkbook, keptFacts } from '../kept-kinds.js';
import { invalid, optionalPart, type Budget } from './budget.js';
import { captureXml } from './capture.js';
import { ChartSummary, otherChart } from './chart-summary.js';
import { partRules, PivotRules, type PivotRecord, type StyleTables } from './kept-rules.js';
import { pivotSummary } from './pivot-summary.js';
import type { Package, Relationships } from './package.js';

const isKeptKind = (kind: string): kind is KeptKind => Object.hasOwn(keptKinds, kind);

interface KeptContext extends StyleTables {
  readonly imageIds: ReadonlyMap<string, number>;
  readonly excel2007: boolean;
}

/** Follows relationships to the parts below kept content. Every method throws if one of the
 * needed parts is missing, malformed or of a kind that is not kept. */
export class KeptParts {
  // A part that is being read, or that failed, has no value.
  readonly #parts = new Map<string, KeptPart | undefined>();
  readonly #charts = new Map<KeptPart, LoadedChartOptions>();
  readonly #caches = new WeakMap<KeptPart, PivotRecord>();

  constructor(
    private readonly pkg: Package,
    private readonly budget: Budget,
    private readonly context: KeptContext,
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
  /** What was read of a chart. Undefined for any other target. */
  chart(target: KeptRelationship['target']): LoadedChartOptions | undefined {
    if (!('kind' in target)) return undefined;
    return target.kind === 'chartEx' ? otherChart : this.#charts.get(target);
  }
  pivotTables(rels: Relationships): KeptPart[] {
    return [...rels.values()].flatMap(({ kind, target }) =>
      kind === 'pivotTable' ? (optionalPart(() => this.#part(target, kind, 1)) ?? []) : [],
    );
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
    const imageId = kind === 'image' ? this.context.imageIds.get(target) : undefined;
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
    return { kind, content, ...(kind === 'image' && { extension }), relationships: [] };
  }
  #markup(path: string, kind: KeptKind, bytes: Uint8Array, depth: number): KeptPart {
    const { uri, root } = keptFacts[kind].markup ?? invalid();
    const rules = partRules(kind, this.budget, this.context);
    const summary = kind === 'chart' ? new ChartSummary() : undefined;
    const content = captureXml(bytes, this.budget, {
      attribute: (attribute, element) => rules.attribute(attribute, element),
      formula: (node) => rules.formula(node),
      element(node, parent) {
        if (!parent && (node.name !== root || node.uri !== uri)) invalid('PACKAGE');
        const action = rules.element(node, parent);
        if (!action) summary?.open(node);
        return action;
      },
      close(node) {
        rules.close(node);
        summary?.close(node);
      },
    });
    rules.finish();
    const rels = this.pkg.optionalRelationships(path) ?? invalid('PACKAGE');
    const relationships = this.#below(kind, rels, rules.references, depth + 1);
    let part: KeptPart = {
      kind,
      content,
      relationships,
      ...(kind === 'chart' && this.context.excel2007 && { excel2007: true }),
    };
    if (rules instanceof PivotRules) {
      if (kind === 'pivotCacheDefinition') this.#caches.set(part, rules.record);
      if (kind === 'pivotTable') {
        const cache = this.#caches.get(pivotCache(part) ?? invalid('PACKAGE'));
        const pivot = optionalPart(() =>
          pivotSummary(rules.record, cache!, this.context.numberFormats),
        );
        if (pivot) part = { ...part, pivot };
      }
    }
    if (summary) this.#charts.set(part, summary.options);
    return part;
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
