import type { Relationship as RelationshipRecord } from './parts.js';
import { themeContentType, themeXml } from '../theme.js';
import type { WorkbookImage } from '../../core/image.js';
import { drawingNs } from '../drawing.js';
import { officeRels, spreadsheet } from '../xml.js';
import { type Budget, invalid } from './budget.js';
import { type XmlNode } from './node.js';
import { resolveTarget, relsPath } from './paths.js';
import { parseXml } from './xml.js';

const pkg = 'http://schemas.openxmlformats.org/package/2006';
const content = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const types = {
  workbook: 'sheet.main',
  worksheet: 'worksheet',
  table: 'table',
  comments: 'comments',
  styleSheet: 'styles',
  sst: 'sharedStrings',
};
type Kind = keyof typeof types;
const coreRelationship = pkg + '/relationships/metadata/core-properties';
const propertyTypes = {
  'core-properties': 'application/vnd.openxmlformats-package.core-properties+xml',
  'extended-properties': 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
};

export interface Relationship {
  kind: string;
  target: string;
}
export type Relationships = Map<string, Relationship>;

export function single(rels: Relationships, kind: string): string | undefined {
  let result: string | undefined;
  for (const item of rels.values())
    if (item.kind === kind) {
      if (result) invalid('PACKAGE');
      result = item.target;
    }
  return result;
}

// The supported package graph is acyclic. Each model part is consumed at most once.
export class Package {
  readonly #overrides = new Map<string, string>();
  readonly #defaults = new Map<string, string>();
  readonly #visited = new Set<string>();
  constructor(
    private readonly parts: Map<string, Uint8Array>,
    private readonly budget: Budget,
  ) {
    const root = this.#xml('[Content_Types].xml');
    if (root.name !== 'Types' || root.uri !== pkg + '/content-types') invalid('PACKAGE');
    for (const node of root.children) {
      const { PartName, Extension, ContentType } = node.attrs;
      if (node.uri !== root.uri || !ContentType) invalid('PACKAGE');
      if (/macroEnabled|vbaProject/i.test(ContentType)) invalid('UNSUPPORTED');
      if (node.name === 'Override' && PartName?.startsWith('/')) {
        const path = resolveTarget('', PartName);
        if (this.#overrides.has(path)) invalid('PACKAGE');
        this.#overrides.set(path, ContentType);
      } else if (node.name === 'Default' && Extension) {
        const ext = Extension.toLowerCase();
        if (this.#defaults.has(ext)) invalid('PACKAGE');
        this.#defaults.set(ext, ContentType);
      } else invalid('PACKAGE');
    }
  }
  #xml(path: string, consume?: Parameters<typeof parseXml>[2]): XmlNode {
    const data = this.parts.get(path);
    if (!data || this.#visited.has(path)) invalid('PACKAGE');
    this.#visited.add(path);
    return parseXml(data, this.budget, consume);
  }
  #type(path: string): string | undefined {
    return (
      this.#overrides.get(path) ??
      this.#defaults.get(path.slice(path.lastIndexOf('.') + 1).toLowerCase())
    );
  }
  checkType(path: string, kind: Kind): void {
    if (this.#type(path) !== content + types[kind] + '+xml') invalid('PACKAGE');
  }
  read(path: string, kind: Kind, consume?: Parameters<typeof parseXml>[2]): XmlNode {
    this.checkType(path, kind);
    const root = this.#xml(path, consume);
    if (root.uri !== spreadsheet || root.name !== kind) invalid('PACKAGE');
    return root;
  }
  theme(path: string): string {
    if (this.#type(path) !== themeContentType) invalid('PACKAGE');
    this.budget.check('maxThemeBytes', this.parts.get(path)?.length ?? invalid('PACKAGE'));
    this.relationships(path, []);
    return themeXml(this.#xml(path), this.budget);
  }
  media(): { images: WorkbookImage[]; imageIds: Map<string, number> } {
    const images: WorkbookImage[] = [],
      imageIds = new Map<string, number>();
    const paths = [...this.parts.keys()].filter((path) => path.startsWith('xl/media/'));
    // ZIP directory order need not match image registration order.
    paths.sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
    for (const path of paths) {
      const type = this.#type(path);
      const extension =
        type === 'image/png'
          ? 'png'
          : type === 'image/gif'
            ? 'gif'
            : type === 'image/jpeg' || type === 'image/jpg'
              ? 'jpeg'
              : undefined;
      if (!extension) invalid('UNSUPPORTED');
      const buffer = this.parts.get(path)!;
      if (!buffer.length) invalid();
      this.budget.take('maxImages');
      this.budget.take('maxImageBytes', buffer.length);
      imageIds.set(path, images.length);
      const filename = path.slice(path.lastIndexOf('/') + 1);
      const dot = filename.lastIndexOf('.');
      const name = dot > 0 ? filename.slice(0, dot) : filename;
      images.push({ type: 'image', name, index: images.length, extension, buffer });
      this.#visited.add(path);
    }
    return { images, imageIds };
  }
  drawing(path: string): XmlNode {
    if (this.#type(path) !== 'application/vnd.openxmlformats-officedocument.drawing+xml')
      invalid('PACKAGE');
    const root = this.#xml(path, (_node, parent) => {
      if (parent?.name === 'wsDr' && parent.uri === drawingNs) this.budget.take('maxImageAnchors');
      return false;
    });
    if (root.name !== 'wsDr' || root.uri !== drawingNs) invalid('PACKAGE');
    return root;
  }
  noteDrawing(path: string): XmlNode {
    if (this.#type(path) !== 'application/vnd.openxmlformats-officedocument.vmlDrawing')
      invalid('PACKAGE');
    const root = this.#xml(path, (node) => {
      if (node.uri === 'urn:schemas-microsoft-com:vml' && node.name === 'shape')
        this.budget.take('maxNoteShapes');
      return false;
    });
    if (root.name !== 'xml') invalid('PACKAGE');
    return root;
  }
  propertyPart(rels: Relationships, kind: keyof typeof propertyTypes): XmlNode | undefined {
    const path = single(rels, kind);
    if (!path) return undefined;
    if (this.#type(path) !== propertyTypes[kind]) invalid('PACKAGE');
    return this.#xml(path);
  }
  relationships(
    source: string,
    allowed: readonly string[],
    collect?: (record: Readonly<RelationshipRecord>) => void,
  ): Relationships {
    const path = relsPath(source);
    const result: Relationships = new Map();
    if (!this.parts.has(path)) return result;
    if (this.#type(path) !== 'application/vnd.openxmlformats-package.relationships+xml')
      invalid('PACKAGE');
    const root = this.#xml(path);
    if (root.name !== 'Relationships' || root.uri !== pkg + '/relationships') invalid('PACKAGE');
    for (const node of root.children) {
      this.budget.take('maxRelationships');
      const { Id, Type, Target, TargetMode = 'Internal' } = node.attrs;
      if (
        node.uri !== root.uri ||
        node.name !== 'Relationship' ||
        !Id ||
        !Type ||
        !Target ||
        result.has(Id)
      )
        invalid('PACKAGE');
      const kind =
        Type === coreRelationship
          ? 'core-properties'
          : Type.startsWith(officeRels + '/')
            ? Type.slice(officeRels.length + 1)
            : '';
      if (kind === 'core-properties' && Type !== coreRelationship) invalid('PACKAGE');
      if (!allowed.includes(kind)) invalid('UNSUPPORTED');
      if (TargetMode === 'External') {
        if (kind !== 'hyperlink') invalid('UNSUPPORTED');
        result.set(Id, { kind, target: Target });
      } else {
        if (TargetMode !== 'Internal' || kind === 'hyperlink') invalid('PACKAGE');
        const target = resolveTarget(source, Target);
        if (!this.parts.has(target) || target === source) invalid('PACKAGE');
        result.set(Id, { kind, target });
      }
      // Keep the original target for callers only after validating the resolved path.
      if (collect) {
        const record: RelationshipRecord = { Id, Type, Target };
        if (node.attrs.TargetMode !== undefined) record.TargetMode = TargetMode;
        collect(Object.freeze(record));
      }
    }
    return result;
  }
}
