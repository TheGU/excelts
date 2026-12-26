import { movedChartOptions } from './chart-options.js';
import { followPivotTable, movedBody, movedSource } from './pivot-table.js';
import type { ReferenceMoves } from './reference-moves.js';
import { Range } from './range.js';
import { moveArea } from './splice.js';
import {
  isBytes,
  slotRange,
  type CellsSlot,
  type KeptChart,
  type KeptDrawing,
  type KeptPart,
  type KeptRelationship,
  type KeptXml,
} from './preserved.js';
import type { Worksheet } from './worksheet.js';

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

/** Moves the cells that the kept charts, shapes and pivot tables of a workbook name. */
export class KeptMoves {
  // Tables of several sheets can share a cache, and must still do so afterwards.
  readonly #parts = new Map<KeptPart, KeptPart>();

  constructor(private readonly moves: ReferenceMoves) {}

  /** Stage the content of one sheet. Undefined if nothing changes. */
  stage(sheet: Worksheet, own: boolean): (() => void) | undefined {
    const { preserved } = sheet;
    const { drawings, pivotTables } = preserved ?? {};
    const drawn = drawings?.map((drawing) => this.#drawing(drawing, own));
    const tables = pivotTables?.map((table) => [table, this.#table(table, own)] as const);
    if (same(drawings, drawn) && !tables?.some(([before, after]) => before !== after))
      return undefined;
    const content = {
      ...preserved,
      ...(drawn && { drawings: drawn }),
      ...(tables && { pivotTables: tables.flatMap(([, after]) => after ?? []) }),
    };
    return () => {
      sheet.movePreserved(content);
      for (const [before, after] of tables ?? []) if (after) followPivotTable(before, after);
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
    if (xml === drawing.xml && relationships === drawing.relationships) return drawing;
    const { chart } = drawing;
    return {
      ...drawing,
      xml,
      relationships,
      // A chart with a workbook of its own did not change.
      ...(chart && relationships !== drawing.relationships && { chart: this.#chart(chart) }),
    };
  }
  /** What the handle of a chart says must agree with the markup. */
  #chart(chart: KeptChart): KeptChart {
    const options = movedChartOptions(chart.options, (text) => this.moves.formula(text, false));
    return options ? { ...chart, options } : chart;
  }
  #table(table: KeptPart, own: boolean): KeptPart | undefined {
    const next = this.#part(table);
    if (isBytes(next.content)) return next;
    let gone = false;
    let place: Range | undefined;
    const content = refill(next.content, (slot) => {
      const range = own && slot.role === 'place' ? slotRange(slot.text) : undefined;
      if (!range || slot.role !== 'place') return slot.text;
      place = movedBody(range, slot.above ?? 0, this.moves.lines);
      gone ||= !place;
      return !place || place === range ? slot.text : place.shortRange;
    });
    if (gone) return undefined;
    if (content === next.content && next === table) return table;
    const { pivot } = table;
    if (!pivot) return { ...next, content };
    const { source } = pivot;
    return {
      ...next,
      content,
      pivot: {
        ...pivot,
        ...(place && { area: place.range }),
        ...(source !== undefined && { source: movedSource(source, this.moves) }),
      },
    };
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
