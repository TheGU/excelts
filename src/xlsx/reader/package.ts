import type { Relationship as RelationshipRecord } from './parts.js';
import { themeXml } from '../theme.js';
import { dynamicCells } from '../dynamic-arrays.js';
import { cellImages } from './cell-images.js';
import type { CellImage } from '../../core/value.js';
import { isImageExtension, type WorkbookImage } from '../../core/image.js';
import { isAnchor } from '../drawing.js';
import { drawingNs, officeRelationship, spreadsheet } from '../xml.js';
import { drawingKinds, keptKinds } from '../../core/preserved.js';
import { vendorRelationship } from '../kept-kinds.js';
import { type Budget, invalid, optional, optionalPart, XlsxReadError } from './budget.js';
import { type XmlNode } from './node.js';
import { resolveTarget, relsPath } from './paths.js';
import { type MarkupSink, parseXml } from './xml.js';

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
  'sheetMetadata',
  'richValueRel',
  'rdRichValue',
  'rdRichValueStructure',
]);

// What the reader keeps without a model, by the kind of part that refers to it.
const kept: Readonly<Record<string, readonly string[]>> = {
  ...keptKinds,
  drawing: drawingKinds,
  worksheet: ['pivotTable'],
};
// A VML part links only header pictures, and a rich value list only pictures in cells.
const optionalSources = ['vmlDrawing', 'richValueRel'];

// The parts of pictures in cells have types of Microsoft, not of the standard.
const richTypes = new Map(
  [
    '2022/10/relationships/richValueRel',
    '2017/06/relationships/rdRichValue',
    '2017/06/relationships/rdRichValueStructure',
  ].map((name) => [
    'http://schemas.microsoft.com/office/' + name,
    name.slice(name.lastIndexOf('/') + 1),
  ]),
);

export interface Relationship {
  /** The Office relationship name, or an empty string for any other type. */
  kind: string;
  target: string;
  /** Whether a hyperlink leaves the workbook. */
  external?: boolean;
}
export type Relationships = ReadonlyMap<string, Relationship>;

// Producers write one relationship of each of these kinds. Take the first otherwise.
export function first(rels: Relationships, kind: string): string | undefined {
  for (const item of rels.values()) if (item.kind === kind) return item.target;
  return undefined;
}

export class Package {
  readonly #relationships = new Map<string, Relationships>();
  readonly #broken = new Set<string>();
  constructor(
    private readonly parts: ReadonlyMap<string, Uint8Array>,
    private readonly budget: Budget,
  ) {
    // Relationships, root elements and file names identify the parts, as in ExcelJS.
    if (!parts.has('[Content_Types].xml')) return;
    const root = this.#xml('[Content_Types].xml');
    if (root.name !== 'Types' || root.uri !== pkg + '/content-types') invalid('PACKAGE');
  }
  #xml(path: string, consume?: Parameters<typeof parseXml>[2], sink?: MarkupSink): XmlNode {
    return parseXml(this.parts.get(path) ?? invalid('PACKAGE'), this.budget, consume, sink);
  }
  get workbook(): string {
    const path = first(this.relationships(''), 'officeDocument') ?? 'xl/workbook.xml';
    return this.parts.has(path) ? path : invalid('PACKAGE');
  }
  /** Parts to extract, found by following only the consumed and kept relationship types. */
  needed(): Set<string> {
    const found = new Map([[this.workbook, 'workbook']]);
    const follow = (source: string, from: string) => {
      const only = Object.hasOwn(keptKinds, from);
      const rels =
        only || optionalSources.includes(from)
          ? this.optionalRelationships(source)
          : this.relationships(source);
      for (const { kind, target } of rels?.values() ?? [])
        if ((!only && consumed.has(kind)) || (kind !== 'hyperlink' && kept[from]?.includes(kind)))
          if (!found.has(target)) found.set(target, kind);
    };
    follow('', '');
    // The walk also visits the parts it adds.
    for (const [source, kind] of found) follow(source, kind);
    const names = new Set(found.keys());
    for (const name of this.parts.keys()) if (name.startsWith('xl/media/')) names.add(name);
    return names;
  }
  bytes(path: string): Uint8Array | undefined {
    return this.parts.get(path);
  }
  read(path: string, kind: Kind, consume?: Parameters<typeof parseXml>[2]): XmlNode {
    const root = this.#xml(path, consume);
    if (root.uri !== spreadsheet || root.name !== kind) invalid('PACKAGE');
    return root;
  }
  dynamicCells(): ReadonlySet<number> | undefined {
    const path = first(this.relationships(this.workbook), 'sheetMetadata');
    return path === undefined ? undefined : dynamicCells(() => this.#xml(path));
  }
  /** The pictures in cells, by vm number. A broken part costs only these. */
  cellImages(imageIds: ReadonlyMap<string, number>): ReadonlyMap<number, CellImage> | undefined {
    const rels = this.relationships(this.workbook);
    const part = (kind: string) => {
      const path = first(rels, kind);
      return path === undefined ? undefined : this.#readable(path);
    };
    const linkPath = first(rels, 'richValueRel');
    const links = part('richValueRel'),
      values = part('rdRichValue'),
      structures = part('rdRichValueStructure'),
      metadata = links && values && structures && part('sheetMetadata');
    if (!metadata) return undefined;
    const targets = this.optionalRelationships(linkPath!);
    return cellImages(
      { metadata, values: values!, structures: structures!, links: links! },
      (id) => {
        const target = targets?.get(id)?.target;
        return target === undefined ? undefined : imageIds.get(target);
      },
    );
  }
  /** Nothing in an empty or malformed optional part can be used. */
  #readable(path: string): XmlNode | undefined {
    try {
      return this.#xml(path);
    } catch (error) {
      if (error instanceof XlsxReadError && error.code === 'XML') return undefined;
      throw error;
    }
  }
  theme(path: string): string | undefined {
    this.budget.check('maxThemeBytes', this.parts.get(path)?.length ?? invalid('PACKAGE'));
    // Exports have a default.
    const root = this.#readable(path);
    return root && optional(() => themeXml(root, this.budget, true));
  }
  media(): { images: WorkbookImage[]; imageIds: Map<string, number> } {
    const images: WorkbookImage[] = [],
      imageIds = new Map<string, number>();
    const paths = [...this.parts.keys()].filter((path) => path.startsWith('xl/media/'));
    // ZIP directory order need not match image registration order.
    paths.sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
    for (const path of paths) {
      // As in ExcelJS, the file name alone supplies the media name and type.
      // The bytes stay opaque.
      const filename = path.slice(path.lastIndexOf('/') + 1);
      const dot = filename.lastIndexOf('.');
      const extension = filename.slice(dot + 1) as WorkbookImage['extension'];
      const buffer = this.parts.get(path)!;
      if (dot < 1 || !isImageExtension(extension) || !buffer.length) continue;
      this.budget.take('maxImages');
      this.budget.take('maxImageBytes', buffer.length);
      imageIds.set(path, images.length);
      const name = filename.slice(0, dot);
      images.push({ type: 'image', name, index: images.length, extension, buffer });
    }
    return { images, imageIds };
  }
  drawing(path: string, sink?: MarkupSink): XmlNode {
    const count = (node: XmlNode, parent: XmlNode) => {
      // Count the direct records and the anchors inside their wrappers.
      if ((parent?.name === 'wsDr' && parent.uri === drawingNs) || isAnchor(node))
        this.budget.take('maxImageAnchors');
      return false;
    };
    const root = this.#xml(path, count, sink);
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
  /** A broken part costs only the header pictures. */
  headerDrawing(path: string): XmlNode | undefined {
    return optionalPart(() => this.noteDrawing(path));
  }
  propertyPart(kind: 'core-properties' | 'extended-properties'): XmlNode | undefined {
    const path = first(this.relationships(''), kind);
    return path === undefined ? undefined : this.#readable(path);
  }
  /** The relationships of a part that the workbook can do without. Undefined if they are broken. */
  optionalRelationships(source: string): Relationships | undefined {
    const rels = this.#broken.has(source)
      ? undefined
      : optionalPart(() => this.relationships(source));
    if (!rels) this.#broken.add(source);
    return rels;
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
          : (richTypes.get(Type) ?? (officeRelationship(Type) || vendorRelationship(Type)));
      // Link targets are inert text. Only internal parts are ever resolved.
      if (kind === 'hyperlink')
        result.set(Id, { kind, target: Target, external: TargetMode === 'External' });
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
