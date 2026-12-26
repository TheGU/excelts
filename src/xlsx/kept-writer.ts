import { imageContentType, type ImagePart, type ImagePlacement } from '../core/image.js';
import type { KeptDrawing, KeptPart, KeptRelationship, KeptXml } from '../core/preserved.js';
import type { Worksheet } from '../core/worksheet.js';
import { anchorXml } from './drawing.js';
import { embeddedWorkbook, keptFacts } from './kept-kinds.js';
import { invalid } from './reader/budget.js';
import { declaration, markupAttribute, officeRels } from './xml.js';

/** Everything one drawing part holds. */
export interface DrawingContents {
  readonly images: readonly ImagePlacement[];
  readonly drawings: readonly KeptDrawing[];
}

/** What a sheet draws, or undefined if it needs no drawing part. */
export function drawingContents(sheet: Worksheet): DrawingContents | undefined {
  const images = sheet.getImages();
  const drawings = sheet.preserved?.drawings ?? [];
  return images.length || drawings.length ? { images, drawings } : undefined;
}

/** How kept anchors take part in a drawing that also holds pictures. */
export interface KeptAnchors {
  /** An ID for each picture that no kept shape has. */
  readonly ids: readonly number[];
  combine(pictures: readonly string[]): string;
}

function pictureIds({ images, drawings }: DrawingContents): number[] {
  const taken = new Set(drawings.flatMap(({ shapeIds }) => shapeIds));
  let id = 0;
  return images.map(() => {
    while (taken.has(++id));
    return id;
  });
}

const isBytes = (content: KeptPart['content']): content is Uint8Array => !Array.isArray(content);

/** Names the kept parts of one package and writes each of them once. */
export class KeptWriter {
  readonly #paths = new Map<KeptPart, string>();
  readonly #counts = new Map<string, number>();

  constructor(
    /** Receives a path below xl/ and the relationships of the part. */
    private readonly emit: (
      path: string,
      content: string | Uint8Array,
      relationships: string[],
    ) => void,
    private readonly types: Set<string>,
    private readonly media: readonly ImagePart[],
  ) {}

  anchors(contents: DrawingContents, relationships: string[]): KeptAnchors | undefined {
    const { drawings } = contents;
    if (!drawings.length) return undefined;
    return {
      ids: pictureIds(contents),
      combine: (pictures) => {
        // Anchors that show the same picture or chart share a relationship.
        const known = new Map<string, string>();
        const content: string[] = [];
        let next = 0;
        for (let i = 0; i <= pictures.length; i++) {
          for (; next < drawings.length; next++) {
            const drawing = drawings[next]!;
            if (drawing.index > i && i < pictures.length) break;
            content.push(this.#anchor(drawing, known, relationships));
          }
          if (i < pictures.length) content.push(pictures[i]!);
        }
        return content.join('');
      },
    };
  }
  #anchor(drawing: KeptDrawing, known: Map<string, string>, relationships: string[]): string {
    const ids = new Map<string, string>();
    for (const { id, target } of drawing.relationships) {
      const attributes = this.#target(target);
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

  #fill(xml: KeptXml, ids: ReadonlyMap<string, string>): string {
    return xml
      .map((item) => {
        if (typeof item === 'string') return item;
        if (item.slot === 'corner') return anchorXml(item.element, item, item.prefix);
        if (item.slot === 'relationship')
          return ` ${item.attribute}="${ids.get(item.id) ?? invalid()}"`;
        return invalid();
      })
      .join('');
  }

  // Every folder of a kept part lies directly below xl/.
  #target(target: KeptRelationship['target']): string {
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
    return attributes(keptFacts[target.kind].type, '../' + this.part(target));
  }

  /** The path of a part below xl/. The first call writes it and the parts it refers to. */
  part(part: KeptPart): string {
    const known = this.#paths.get(part);
    if (known) return known;
    const { path: stem, markup } = keptFacts[part.kind];
    const number = (this.#counts.get(stem) ?? 0) + 1;
    this.#counts.set(stem, number);
    const path = `${stem}${number}.${markup ? 'xml' : part.extension}`;
    this.#paths.set(part, path);
    const relationships = part.relationships.map(
      ({ id, target }) => `<Relationship Id="${markupAttribute(id)}" ${this.#target(target)}/>`,
    );
    const { content, kind } = part;
    if (isBytes(content)) {
      const extension = (part.extension ?? invalid()).toLowerCase();
      this.types.add(
        kind === 'image'
          ? `<Default Extension="${extension}" ContentType="${imageContentType(extension)}"/>`
          : `<Override PartName="/xl/${path}" ContentType="${embeddedWorkbook.contentType}"/>`,
      );
      this.emit(path, content, relationships);
    } else {
      const { contentType } = markup ?? invalid();
      this.types.add(`<Override PartName="/xl/${path}" ContentType="${contentType}"/>`);
      this.emit(path, declaration + this.#fill(content, new Map()), relationships);
    }
    return path;
  }
}
