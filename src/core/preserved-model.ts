import { byteView } from './bytes.js';
import { checkedKeptChart } from './chart.js';
import { checkedKeptShape } from './shape.js';
import { isImageExtension, type ImagePlacementModel } from './image.js';
import {
  drawingKinds,
  drawnCopies,
  keptKinds,
  opaqueKinds,
  pivotCache,
  slotRange,
  type CellsSlot,
  type KeptDrawing,
  type KeptKind,
  type KeptPart,
  type KeptRelationship,
  type KeptSlot,
  type KeptXml,
  type PivotSummary,
  type PreservedContent,
} from './preserved.js';
import { isPivotFunction, rangeSource, sourceRange, type PivotSource } from './pivot-table.js';
import { Range } from './range.js';
import { copyStyle, type CellStyle } from './style.js';

/** The copy of each part in one transfer. A part that is being copied has no value yet. */
export type KeptCopies = Map<object, KeptPart | undefined>;

type Input = Readonly<Record<string, unknown>>;

function invalid(): never {
  throw new TypeError('Invalid preserved worksheet content');
}
function record(value: unknown): Input {
  return value !== null && typeof value === 'object' ? (value as Input) : invalid();
}
function list<T>(value: unknown, copy: (item: unknown) => T): T[] {
  return Array.isArray(value) ? Array.from(value, copy) : invalid();
}
function text(value: unknown): string {
  return typeof value === 'string' &&
    value.isWellFormed() &&
    !/[\0-\x08\v\f\x0E-\x1F\uFFFE\uFFFF]/.test(value)
    ? value
    : invalid();
}
function count(value: unknown, least = 0): number {
  return Number.isSafeInteger(value) && (value as number) >= least ? (value as number) : invalid();
}
function name(value: unknown, pattern: RegExp): string {
  const result = text(value);
  return pattern.test(result) ? result : invalid();
}
const attributeName = /^([A-Za-z_][\w.-]*:)?[A-Za-z_][\w.-]*$/;
const prefixName = /^([A-Za-z_][\w.-]*)?$/;

function copyCells(input: Input): CellsSlot {
  const cells = { slot: 'cells', text: text(input.text) } as const;
  const { role } = input;
  if (role === 'formula' && input.attribute == null) return { ...cells, role };
  const attribute = name(input.attribute, attributeName);
  if (role === 'formula') return { ...cells, role, attribute };
  if (!slotRange(cells.text)) invalid();
  if (role === 'place') {
    const above = input.above == null ? 0 : count(input.above);
    return { ...cells, role, attribute, ...(above && { above }) };
  }
  return role === 'source' ? { ...cells, role, attribute, sheet: text(input.sheet) } : invalid();
}
function copySlot(value: unknown): KeptSlot {
  const input = record(value);
  const { slot } = input;
  if (slot === 'corner') {
    const { element, editAs } = input;
    if (element !== 'from' && element !== 'to') invalid();
    if (editAs != null && editAs !== 'oneCell' && editAs !== 'absolute') invalid();
    return {
      slot,
      element,
      ...(editAs && { editAs }),
      prefix: name(input.prefix, prefixName),
      nativeCol: count(input.nativeCol),
      nativeColOff: count(input.nativeColOff),
      nativeRow: count(input.nativeRow),
      nativeRowOff: count(input.nativeRowOff),
    };
  }
  if (slot === 'cells') return copyCells(input);
  const attribute = name(input.attribute, attributeName);
  switch (slot) {
    case 'relationship':
      return { slot, attribute, id: text(input.id) };
    case 'differential':
      return { slot, attribute, style: copyStyle(record(input.style) as CellStyle) };
    case 'numberFormat':
      return { slot, attribute, code: text(input.code) || invalid() };
    case 'cache':
      return { slot, attribute, id: count(input.id) };
    default:
      return invalid();
  }
}
// The text between the slots is taken as it is. It came from the capture of a file.
const copyMarkup = (value: unknown): KeptXml =>
  list(value, (item) => (typeof item === 'string' ? text(item) : copySlot(item)));
/** The IDs of the slots of one type. */
const slotIds = (xml: KeptXml, slot: 'relationship' | 'cache') =>
  xml.flatMap((item) => (typeof item !== 'string' && item.slot === slot ? [item.id] : []));

/** Copies the kept content of one worksheet into or out of a model. Checks everything
 * that a save relies on, since a caller can change the model. */
export function copyPreserved(
  input: PreservedContent,
  copies: KeptCopies,
  checkImage: (id: number) => void,
  copyPicture: (picture: ImagePlacementModel) => ImagePlacementModel,
): PreservedContent | undefined {
  function relationship(value: unknown, kinds: readonly string[]): KeptRelationship {
    const input = record(value);
    const id = text(input.id);
    const target = record(input.target);
    if ('link' in target) {
      const link = text(target.link);
      const { external } = target;
      if (typeof external !== 'boolean' || !kinds.includes('hyperlink')) invalid();
      if (!external && !link.startsWith('#')) invalid();
      return { id, target: { link, external } };
    }
    if ('imageId' in target) {
      if (!kinds.includes('image')) invalid();
      const imageId = count(target.imageId);
      checkImage(imageId);
      return { id, target: { imageId } };
    }
    return { id, target: part(target, kinds) };
  }
  function relationships(value: unknown, kinds: readonly string[]): KeptRelationship[] {
    const result = list(value, (item) => relationship(item, kinds));
    return new Set(result.map(({ id }) => id)).size === result.length ? result : invalid();
  }

  function part(input: Input, kinds: readonly string[]): KeptPart {
    const kind = input.kind as KeptKind;
    if (!kinds.includes(kind) || !Object.hasOwn(keptKinds, kind)) invalid();
    const known = copies.get(input);
    if (known) return known;
    if (copies.has(input)) invalid();
    copies.set(input, undefined);
    const result = {
      kind,
      ...content(input, kind),
      relationships: relationships(input.relationships, keptKinds[kind]),
      ...(input.excel2007 != null && { excel2007: input.excel2007 === true || invalid() }),
    };
    if (kind === 'pivotTable') {
      if (!pivotCache(result)) invalid();
      if (input.pivot != null) Object.assign(result, { pivot: summary(input.pivot) });
    }
    copies.set(input, result);
    return result;
  }
  function pivotSource(value: unknown): PivotSource {
    if (typeof value !== 'string') return { table: text(record(value).table) };
    const { sheet, range } = sourceRange(text(value));
    return rangeSource(sheet, range);
  }
  function summary(value: unknown): PivotSummary {
    const input = record(value);
    const { source } = input;
    return {
      name: text(input.name),
      area: Range.parse(text(input.area)).range,
      ...(source != null && { source: pivotSource(source) }),
      rows: list(input.rows, text),
      columns: list(input.columns, text),
      filters: list(input.filters, text),
      values: list(input.values, (item) => {
        const given = record(item);
        const summed = text(given.function);
        return {
          field: text(given.field),
          function: isPivotFunction(summed) ? summed : invalid(),
          name: text(given.name),
          ...(given.numFmt != null && { numFmt: text(given.numFmt) }),
        };
      }),
    };
  }
  function content(
    { content, extension }: Input,
    kind: KeptKind,
  ): Pick<KeptPart, 'content' | 'extension'> {
    if (opaqueKinds.includes(kind)) {
      const bytes = byteView(content)?.slice();
      if (!bytes?.length) return invalid();
      if (kind !== 'image') return { content: bytes };
      return isImageExtension(extension)
        ? { content: bytes, extension: text(extension) }
        : invalid();
    }
    const xml = copyMarkup(content);
    // Only the data of SmartArt refers to its owner, and only a pivot table to a cache.
    if (kind !== 'diagramData' && slotIds(xml, 'relationship').length) invalid();
    if (kind !== 'pivotTable' && slotIds(xml, 'cache').length) invalid();
    return { content: xml };
  }

  function picture(value: unknown): ImagePlacementModel {
    record(value);
    return copyPicture(value as ImagePlacementModel);
  }
  function described<T>(value: unknown, xml: KeptXml, check: (input: T, xml: KeptXml) => T): T {
    record(value);
    try {
      return check(value as T, xml);
    } catch {
      return invalid();
    }
  }
  function drawing(value: unknown): KeptDrawing {
    const input = record(value);
    const xml = copyMarkup(input.xml);
    const links = relationships(input.relationships, drawingKinds);
    const targets = new Map(links.map(({ id, target }) => [id, target]));
    if (slotIds(xml, 'cache').length) invalid();
    if (slotIds(xml, 'relationship').some((id) => !targets.has(id as string))) invalid();
    for (const target of targets.values())
      for (const id of 'kind' in target ? drawnCopies(target) : []) {
        const drawn = targets.get(id);
        if (!drawn || !('kind' in drawn) || drawn.kind !== 'diagramDrawing') invalid();
      }
    return {
      index: count(input.index),
      xml,
      shapeIds: list(input.shapeIds, (id) => count(id, 1)),
      relationships: links,
      ...(input.pictures != null && {
        pictures: list(input.pictures, picture),
      }),
      ...(input.chart != null && { chart: described(input.chart, xml, checkedKeptChart) }),
      ...(input.shape != null && { shape: described(input.shape, xml, checkedKeptShape) }),
    };
  }

  const { drawings, pivotTables } = record(input);
  const result = {
    ...(drawings != null && { drawings: list(drawings, drawing) }),
    ...(pivotTables != null && {
      pivotTables: list(pivotTables, (item) => part(record(item), ['pivotTable'])),
    }),
  };
  return Object.keys(result).length ? result : undefined;
}
