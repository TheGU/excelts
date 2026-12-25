import type { Relationship as RelationshipRecord } from './parts.js';
import { themeXml } from '../theme.js';
import type { WorkbookImage } from '../../core/image.js';
import { drawingNs } from '../drawing.js';
import { officeRels, spreadsheet } from '../xml.js';
import { type Budget, invalid, optional } from './budget.js';
import { type XmlNode } from './node.js';
import { resolveTarget, relsPath } from './paths.js';
import { parseXml } from './xml.js';

const pkg = 'http://schemas.openxmlformats.org/package/2006';
type Kind = 'workbook' | 'worksheet' | 'table' | 'comments' | 'styleSheet' | 'sst';

// Relationship types leading to parts this reader consumes. Parts reached only
// through other types, such as charts, macros or pivot caches, are skipped.
const consumed = new Set([
  'officeDocument',
  'core-properties',
  'extended-properties',
  'worksheet',
  'styles',
  'sharedStrings',
  'theme',
  'table',
  'comments',
  'vmlDrawing',
  'drawing',
]);

export interface Relationship {
  /** The Office relationship name, or an empty string for any other type. */
  kind: string;
  target: string;
}
export type Relationships = ReadonlyMap<string, Relationship>;

// Producers write one relationship of each of these kinds. Take the first otherwise.
export function first(rels: Relationships, kind: string): string | undefined {
  for (const item of rels.values()) if (item.kind === kind) return item.target;
  return undefined;
}

export class Package {
  readonly #types = new Map<string, string>();
  readonly #relationships = new Map<string, Relationships>();
  constructor(
    private readonly parts: ReadonlyMap<string, Uint8Array>,
    private readonly budget: Budget,
  ) {
    if (!parts.has('[Content_Types].xml')) return;
    const root = this.#xml('[Content_Types].xml');
    if (root.name !== 'Types' || root.uri !== pkg + '/content-types') invalid('PACKAGE');
    // Relationships and root elements identify the parts. Only pictures also need
    // their declared type. Overrides are stored with their leading slash.
    for (const { name, uri, attrs } of root.children) {
      const key = name === 'Override' ? attrs.PartName : attrs.Extension?.toLowerCase();
      if (uri === root.uri && key && attrs.ContentType && !this.#types.has(key))
        this.#types.set(key, attrs.ContentType);
    }
  }
  #xml(path: string, consume?: Parameters<typeof parseXml>[2]): XmlNode {
    return parseXml(this.parts.get(path) ?? invalid('PACKAGE'), this.budget, consume);
  }
  get workbook(): string {
    const path = first(this.relationships(''), 'officeDocument') ?? 'xl/workbook.xml';
    return this.parts.has(path) ? path : invalid('PACKAGE');
  }
  /** Parts to extract, found by following only the consumed relationship types. */
  needed(): Set<string> {
    const found = new Set([this.workbook]);
    const follow = (source: string) => {
      for (const { kind, target } of this.relationships(source).values())
        if (consumed.has(kind)) found.add(target);
    };
    follow('');
    // The walk also visits the parts it adds.
    for (const source of found) follow(source);
    for (const name of this.parts.keys()) if (name.startsWith('xl/media/')) found.add(name);
    return found;
  }
  read(path: string, kind: Kind, consume?: Parameters<typeof parseXml>[2]): XmlNode {
    const root = this.#xml(path, consume);
    if (root.uri !== spreadsheet || root.name !== kind) invalid('PACKAGE');
    return root;
  }
  theme(path: string): string | undefined {
    this.budget.check('maxThemeBytes', this.parts.get(path)?.length ?? invalid('PACKAGE'));
    const root = this.#xml(path);
    return optional(() => themeXml(root, this.budget));
  }
  media(): { images: WorkbookImage[]; imageIds: Map<string, number> } {
    const images: WorkbookImage[] = [],
      imageIds = new Map<string, number>();
    const paths = [...this.parts.keys()].filter((path) => path.startsWith('xl/media/'));
    // ZIP directory order need not match image registration order.
    paths.sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
    for (const path of paths) {
      const filename = path.slice(path.lastIndexOf('/') + 1);
      const dot = filename.lastIndexOf('.');
      const buffer = this.parts.get(path)!;
      if (dot < 1 || !buffer.length) continue;
      const suffix = filename.slice(dot + 1).toLowerCase();
      const type = this.#types.get('/' + path) ?? this.#types.get(suffix);
      const known = /^image\/(png|gif|jpe?g)$/.exec(type ?? '')?.[1]?.replace('jpg', 'jpeg');
      const extension = (known ?? suffix) as WorkbookImage['extension'];
      this.budget.take('maxImages');
      this.budget.take('maxImageBytes', buffer.length);
      imageIds.set(path, images.length);
      const name = filename.slice(0, dot);
      images.push({ type: 'image', name, index: images.length, extension, buffer });
    }
    return { images, imageIds };
  }
  drawing(path: string): XmlNode {
    const root = this.#xml(path, (_node, parent) => {
      if (parent?.name === 'wsDr' && parent.uri === drawingNs) this.budget.take('maxImageAnchors');
      return false;
    });
    if (root.name !== 'wsDr' || root.uri !== drawingNs) invalid('PACKAGE');
    return root;
  }
  noteDrawing(path: string): XmlNode {
    return this.#xml(path, (node) => {
      if (node.uri === 'urn:schemas-microsoft-com:vml' && node.name === 'shape')
        this.budget.take('maxNoteShapes');
      return false;
    });
  }
  propertyPart(kind: 'core-properties' | 'extended-properties'): XmlNode | undefined {
    const path = first(this.relationships(''), kind);
    return path === undefined ? undefined : this.#xml(path);
  }
  /** Relationships whose targets are usable. Any other record is skipped. */
  relationships(
    source: string,
    collect?: (record: Readonly<RelationshipRecord>) => void,
  ): Relationships {
    const known = this.#relationships.get(source);
    if (known) return known;
    const path = relsPath(source);
    const result = new Map<string, Relationship>();
    this.#relationships.set(source, result);
    if (!this.parts.has(path)) return result;
    const root = this.#xml(path);
    if (root.name !== 'Relationships' || root.uri !== pkg + '/relationships') invalid('PACKAGE');
    const ids = new Set<string>();
    for (const { uri, name, attrs } of root.children) {
      this.budget.take('maxRelationships');
      const { Id, Type, Target, TargetMode } = attrs;
      if (uri !== root.uri || name !== 'Relationship' || !Id || !Type || !Target) continue;
      // Two targets for one ID leave no way to tell which one a sheet refers to.
      if (ids.has(Id)) invalid('PACKAGE');
      ids.add(Id);
      if (collect) {
        const record: RelationshipRecord = { Id, Type, Target };
        if (TargetMode !== undefined) record.TargetMode = TargetMode;
        collect(Object.freeze(record));
      }
      const kind =
        // LibreOffice spells the rest of this type differently.
        Type.endsWith('/metadata/core-properties')
          ? 'core-properties'
          : Type.startsWith(officeRels + '/')
            ? Type.slice(officeRels.length + 1)
            : '';
      // Link targets are inert text. Only internal parts are ever resolved.
      if (kind === 'hyperlink') result.set(Id, { kind, target: Target });
      else if ((TargetMode ?? 'Internal') === 'Internal') {
        const target = optional(() => resolveTarget(source, Target));
        if (target === undefined) continue;
        // A chart sheet still has a tab position when its part is missing.
        if (!consumed.has(kind) || this.parts.has(target)) result.set(Id, { kind, target });
      }
    }
    return result;
  }
}
