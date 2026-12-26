import type { ReferenceMoves } from './reference-moves.js';
import { Range } from './range.js';
import { moveArea, moveSpan, type GridSplice } from './splice.js';
import {
  isBytes,
  slotRange,
  type CellsSlot,
  type KeptDrawing,
  type KeptPart,
  type KeptRelationship,
  type KeptXml,
  type PreservedContent,
} from './preserved.js';

/** Change the text of slots. Unchanged markup keeps its identity. */
function refill(xml: KeptXml, text: (slot: CellsSlot) => string): KeptXml {
  let changed = false;
  const next = xml.map((item) => {
    if (typeof item === 'string' || item.slot !== 'cells') return item;
    const moved = text(item);
    if (moved === item.text) return item;
    changed = true;
    return { ...item, text: moved };
  });
  return changed ? next : xml;
}

/** The place of a pivot table after an edit, or undefined without any of its cells. Its layout
 * decides its size, so an edit inside leaves the size alone. */
function movePlace(text: string, lines: GridSplice): string | undefined {
  const range = slotRange(text);
  if (!range) return text;
  const { top, left, bottom, right } = range;
  const [first, last] = lines.axis === 'row' ? [top, bottom] : [left, right];
  if (!moveSpan(first, last, lines)) return undefined;
  const start = moveSpan(first, first, lines)?.[0] ?? lines.start;
  if (start === first) return text;
  const by = start - first;
  return lines.axis === 'row'
    ? new Range(top + by, left, bottom + by, right).shortRange
    : new Range(top, left + by, bottom, right + by).shortRange;
}

/** Moves the cells that the kept charts, shapes and pivot tables of a workbook name. */
export class KeptMoves {
  // Tables of several sheets can share a cache, and must still do so afterwards.
  readonly #parts = new Map<KeptPart, KeptPart>();

  constructor(private readonly moves: ReferenceMoves) {}

  /** The content of one sheet after the edit. Unchanged content keeps its identity. */
  content(content: PreservedContent, own: boolean): PreservedContent {
    const { drawings, pivotTables } = content;
    const drawn = drawings?.map((drawing) => this.#drawing(drawing, own));
    const tables = pivotTables?.flatMap((table) => this.#table(table, own) ?? []);
    if (same(drawings, drawn) && same(pivotTables, tables)) return content;
    return {
      ...content,
      ...(drawn && { drawings: drawn }),
      ...(tables && { pivotTables: tables }),
    };
  }

  #text(slot: CellsSlot, own: boolean): string {
    if (slot.role === 'formula') return this.moves.formula(slot.text, own);
    if (slot.role === 'place' || !this.moves.isEdited(slot.sheet)) return slot.text;
    // A cache needs a source, so one without any cell left keeps its range.
    return moveArea(slot.text, this.moves.lines) ?? slot.text;
  }
  #drawing(drawing: KeptDrawing, own: boolean): KeptDrawing {
    const xml = refill(drawing.xml, (slot) => this.#text(slot, own));
    const relationships = this.#relationships(drawing.relationships);
    return xml === drawing.xml && relationships === drawing.relationships
      ? drawing
      : { ...drawing, xml, relationships };
  }
  #table(table: KeptPart, own: boolean): KeptPart | undefined {
    const next = this.#part(table);
    if (!own || isBytes(next.content)) return next;
    let gone = false;
    const content = refill(next.content, (slot) => {
      if (slot.role !== 'place') return slot.text;
      const text = movePlace(slot.text, this.moves.lines);
      gone ||= text === undefined;
      return text ?? slot.text;
    });
    if (gone) return undefined;
    return content === next.content ? next : { ...next, content };
  }

  #part(part: KeptPart): KeptPart {
    let next = this.#parts.get(part);
    if (!next) this.#parts.set(part, (next = this.#moved(part)));
    return next;
  }
  #moved(part: KeptPart): KeptPart {
    const isOwn = ({ target }: KeptRelationship) => 'kind' in target && target.kind === 'package';
    // The formulas of a chart with an embedded workbook refer to that one.
    if (isBytes(part.content) || part.relationships.some(isOwn)) return part;
    const content = refill(part.content, (slot) => this.#text(slot, false));
    const relationships = this.#relationships(part.relationships);
    return content === part.content && relationships === part.relationships
      ? part
      : { ...part, content, relationships };
  }
  #relationships(list: readonly KeptRelationship[]): readonly KeptRelationship[] {
    const next = list.map((item) => {
      const { target } = item;
      if (!('kind' in target)) return item;
      const moved = this.#part(target);
      return moved === target ? item : { ...item, target: moved };
    });
    return same(list, next) ? list : next;
  }
}

const same = <T>(before: readonly T[] | undefined, after: readonly T[] | undefined): boolean =>
  before?.length === after?.length && (before ?? []).every((item, i) => item === after?.[i]);
