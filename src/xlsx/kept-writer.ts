import type { AddedChart } from '../core/chart.js';
import type { AddedShape } from '../core/shape.js';
import { imageContentType, type ImagePart, type ImagePlacement } from '../core/image.js';
import {
  isBytes,
  pivotCache,
  type AttributeSlot,
  type KeptDrawing,
  type KeptPart,
  type KeptRelationship,
  type KeptXml,
} from '../core/preserved.js';
import type { Worksheet } from '../core/worksheet.js';
import { anchorXml } from './drawing.js';
import type { Styles } from './styles.js';
import { embeddedWorkbook, keptFacts } from './kept-kinds.js';
import { invalid } from './reader/budget.js';
import { declaration, markupAttribute, officeRels } from './xml.js';

/** Everything one drawing part holds. */
export interface DrawingContents {
  /** Without the images that a kept drawing shows. */
  readonly images: readonly ImagePlacement[];
  /** Each kept drawing with the number of these images that lie below it. */
  readonly drawings: readonly (readonly [KeptDrawing, number])[];
  /** The same for each new chart and shape. They lie above the kept drawings. */
  readonly added: readonly (readonly [AddedObject, number])[];
}
type AddedObject = AddedChart | AddedShape;
type NewDrawing = Pick<KeptDrawing, 'xml' | 'relationships'>;

/** What a sheet draws, or undefined if it needs no drawing part. */
export function drawingContents(sheet: Worksheet): DrawingContents | undefined {
  const all = sheet.getImages();
  const kept = sheet.preserved?.drawings ?? [];
  const byValue = new Map<string, ImagePlacement[]>();
  if (kept.some(({ pictures }) => pictures))
    for (const image of all) {
      const key = JSON.stringify(image.model);
      const equal = byValue.get(key);
      if (equal) equal.push(image);
      else byValue.set(key, [image]);
    }
  const shown = new Set<ImagePlacement | undefined>();
  const drawings: [KeptDrawing, number][] = [];
  const current = kept.filter(({ pictures = [] }) => {
    const found = pictures.map((model) => byValue.get(JSON.stringify(model))?.shift());
    if (found.includes(undefined)) return false;
    for (const image of found) shown.add(image);
    return true;
  });
  let position = 0;
  let below = 0;
  const countBelow = (index: number) => {
    for (; position < Math.min(index, all.length); position++)
      if (!shown.has(all[position])) below++;
    return below;
  };
  for (const drawing of current) drawings.push([drawing, countBelow(drawing.index)]);
  const added = sheet.addedObjects().map(([item, index]) => [item, countBelow(index)] as const);
  const images = shown.size ? all.filter((image) => !shown.has(image)) : all;
  return images.length || drawings.length || added.length ? { images, drawings, added } : undefined;
}

/** How kept anchors take part in a drawing that also holds pictures. */
export interface KeptAnchors {
  /** An ID for each picture that no other object has. */
  readonly ids: readonly number[];
  combine(pictures: readonly string[]): string;
}

/** The IDs of the pictures and then of the new objects. */
function freeIds({ images, drawings, added }: DrawingContents): number[] {
  const taken = new Set(drawings.flatMap(([{ shapeIds }]) => shapeIds));
  let id = 0;
  return [...images, ...added].map(() => {
    while (taken.has(++id));
    return id;
  });
}

/** Names the kept parts of one package and writes each of them once. */
export class KeptWriter {
  readonly #paths = new Map<KeptPart, string>();
  readonly #counts = new Map<string, number>();
  readonly #caches = new Map<KeptPart, number>();
  /** Whether a written chart depends on the defaults of Excel 2007. */
  excel2007 = false;

  constructor(
    /** Receives a path below xl/ and the relationships of the part. */
    private readonly emit: (
      path: string,
      content: string | Uint8Array,
      relationships: string[],
    ) => void,
    private readonly types: Set<string>,
    private readonly media: readonly ImagePart[],
    private readonly styles: Styles,
    private readonly draw: (object: AddedObject, sheet: Worksheet, id: number) => NewDrawing,
  ) {}

  anchors(
    sheet: Worksheet,
    contents: DrawingContents,
    relationships: string[],
  ): KeptAnchors | undefined {
    const { images, drawings, added } = contents;
    if (!drawings.length && !added.length) return undefined;
    const ids = freeIds(contents);
    const drawn = added.map(([object, below], i) => {
      const id = ids[images.length + i]!;
      return [this.draw(object, sheet, id), below] as const;
    });
    return {
      ids,
      combine: (pictures) => {
        // Anchors that show the same picture or chart share a relationship.
        const known = new Map<string, string>();
        const content: string[] = [];
        let next = 0;
        for (const [drawing, below] of [...drawings, ...drawn]) {
          while (next < below) content.push(pictures[next++]!);
          content.push(this.#anchor(drawing, known, relationships));
        }
        return content.concat(pictures.slice(next)).join('');
      },
    };
  }
  #anchor(drawing: NewDrawing, known: Map<string, string>, relationships: string[]): string {
    const ids = new Map<string, string>();
    const isData = ({ target }: KeptRelationship) =>
      'kind' in target && target.kind === 'diagramData';
    // SmartArt data holds an ID of this drawing, which must be known before.
    const own = drawing.relationships;
    for (const item of [...own.filter((v) => !isData(v)), ...own.filter(isData)]) {
      const { id, target } = item;
      const attributes = this.#target(target, ids);
      let next = known.get(attributes);
      if (!next) {
        next = 'rId' + (relationships.length + 1);
        known.set(attributes, next);
        relationships.push(`<Relationship Id="${next}" ${attributes}/>`);
      }
      ids.set(id, next);
    }
    return this.#fill(drawing.xml, ids);
  }

  #fill(xml: KeptXml, ids: ReadonlyMap<string, string>, part?: KeptPart): string {
    return xml
      .map((item) => {
        if (typeof item === 'string') return item;
        if (item.slot === 'corner') return anchorXml(item.element, item, item.prefix);
        const value = this.#value(item, ids, part);
        return value === undefined ? '' : ` ${item.attribute}="${value}"`;
      })
      .join('');
  }
  #value(slot: AttributeSlot, ids: ReadonlyMap<string, string>, part: KeptPart | undefined) {
    const { styles } = this;
    switch (slot.slot) {
      case 'relationship':
        return ids.get(slot.id) ?? invalid();
      case 'cache':
        return this.#cacheId((part && pivotCache(part)) ?? invalid(), slot.id);
      case 'differential':
        return styles.useStyles ? styles.differential(slot.style) : undefined;
      case 'numberFormat':
        return styles.useStyles ? styles.numberFormat(slot.code) : undefined;
    }
  }
  /** The ID that the first table names, unless another cache has it. */
  #cacheId(cache: KeptPart, preferred: number): number {
    const known = this.#caches.get(cache);
    if (known !== undefined) return known;
    const taken = new Set(this.#caches.values());
    let id = preferred;
    while (taken.has(id)) id = (id + 1) % 2 ** 32;
    this.#caches.set(cache, id);
    return id;
  }
  /** The ID and path of each written pivot cache. */
  get pivotCaches(): [id: number, path: string][] {
    return Array.from(this.#caches, ([cache, id]) => [id, this.part(cache)]);
  }

  // Every folder of a kept part lies directly below xl/.
  #target(target: KeptRelationship['target'], ids?: ReadonlyMap<string, string>): string {
    const attributes = (kind: string, address: string) => `Type="${kind}" Target="${address}"`;
    if ('link' in target)
      return (
        attributes(officeRels + '/hyperlink', markupAttribute(target.link)) +
        (target.external ? ' TargetMode="External"' : '')
      );
    if ('imageId' in target) {
      const { name, extension } = this.media[target.imageId] ?? invalid();
      return attributes(keptFacts.image.type, `../media/${name}.${extension}`);
    }
    return attributes(keptFacts[target.kind].type, '../' + this.part(target, ids));
  }

  /** The path of a part below xl/. The first call writes it and the parts it refers to. */
  part(part: KeptPart, ids: ReadonlyMap<string, string> = new Map()): string {
    const known = this.#paths.get(part);
    if (known) return known;
    const { path: stem, markup } = keptFacts[part.kind];
    const number = (this.#counts.get(stem) ?? 0) + 1;
    this.#counts.set(stem, number);
    const extension = markup ? 'xml' : (part.extension ?? embeddedWorkbook.extension);
    const path = `${stem}${number}.${extension}`;
    if (part.kind !== 'diagramData') this.#paths.set(part, path);
    const relationships = part.relationships.map(
      ({ id, target }) => `<Relationship Id="${markupAttribute(id)}" ${this.#target(target)}/>`,
    );
    if (part.excel2007) this.excel2007 = true;
    const { content, kind } = part;
    if (isBytes(content)) {
      this.types.add(
        kind === 'image'
          ? `<Default Extension="${extension.toLowerCase()}" ContentType="${imageContentType(extension)}"/>`
          : `<Override PartName="/xl/${path}" ContentType="${embeddedWorkbook.contentType}"/>`,
      );
      this.emit(path, content, relationships);
    } else {
      const { contentType } = markup ?? invalid();
      this.types.add(`<Override PartName="/xl/${path}" ContentType="${contentType}"/>`);
      this.emit(path, declaration + this.#fill(content, ids, part), relationships);
    }
    return path;
  }
}
