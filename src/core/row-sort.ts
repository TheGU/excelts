import { parseAddress } from './address.js';
import { Cell, type CellContent } from './cell.js';
import { dateSerial, isDate } from './date.js';
import { ungroupedFormula, type GroupedFormula } from './formula-groups.js';
import { looseFlag } from './loose.js';
import { Range } from './range.js';
import { maxSortKeys } from './sort.js';
import { translateFormula } from './translate.js';
import {
  checkFormula,
  displayText,
  isFormulaFollower,
  isFormulaMaster,
  type StoredCellValue,
} from './value.js';
import type { Worksheet } from './worksheet.js';

/** A column letter, number or key as in `getColumn`. A record can reverse the order. */
export type RowSortKey = string | number | { column: string | number; descending?: boolean };

export interface RowSortOptions {
  /** Put lower case before upper case in texts that are otherwise equal. Without this they are equal. */
  caseSensitive?: boolean;
}

interface SortColumn {
  readonly column: number;
  readonly descending: boolean;
}
interface SortRequest {
  readonly range: Range;
  readonly keys: readonly SortColumn[];
  readonly caseSensitive: boolean;
}

function reason(cause: unknown): string {
  return cause instanceof Error ? cause.message : String(cause);
}

function flag(value: unknown, name: string): boolean {
  const result = looseFlag(value) ?? false;
  if (typeof result !== 'boolean') throw new TypeError(`Expected true or false for ${name}`);
  return result;
}

/** Check the arguments of a sort without touching the worksheet. */
export function sortRequest(
  reference: string,
  keys: RowSortKey | readonly RowSortKey[],
  options: RowSortOptions | null | undefined,
  columnNumber: (column: string | number) => number,
): SortRequest {
  if (typeof reference !== 'string') throw new TypeError('Expected a range such as A2:D100');
  const range = Range.parse(reference);
  const list = Array.from([keys].flat());
  if (!list.length || list.length > maxSortKeys)
    throw new RangeError(`Expected one to ${maxSortKeys} sort keys`);
  const columns = list.map((key): SortColumn => {
    const { column, descending } =
      typeof key === 'object' && key !== null ? key : { column: key, descending: false };
    if (typeof column !== 'string' && typeof column !== 'number')
      throw new TypeError('Expected a column letter, number or key to sort by');
    const number = columnNumber(column);
    if (number < range.left || number > range.right)
      throw new RangeError(`Sort key ${column} is outside ${range.range}`);
    return { column: number, descending: flag(descending, 'descending') };
  });
  return { range, keys: columns, caseSensitive: flag(options?.caseSensitive, 'caseSensitive') };
}

// The order of Excel. Blank cells come last in both directions.
const kinds = { number: 0, text: 1, boolean: 2, error: 3, blank: 4 };

/** The kind of a value and its place among others of this kind. Texts are ranked later. */
interface SortValue {
  readonly kind: number;
  readonly order: number | string;
}

const blank: SortValue = { kind: kinds.blank, order: 0 };
// Excel treats all errors as equal.
const error: SortValue = { kind: kinds.error, order: 0 };

function sortValue(value: StoredCellValue, date1904: boolean): SortValue {
  if (value === null) return blank;
  if (typeof value === 'number') return { kind: kinds.number, order: value };
  if (typeof value === 'string') return { kind: kinds.text, order: value };
  if (typeof value === 'boolean') return { kind: kinds.boolean, order: Number(value) };
  if (isDate(value)) return { kind: kinds.number, order: dateSerial(value, date1904) };
  if ('sharedString' in value) throw new Error('The text of a shared string index is unknown');
  if ('error' in value) return error;
  if (isFormulaFollower(value) || isFormulaMaster(value)) {
    if (value.result === undefined || value.result === null)
      throw new Error('Its formula has no cached result');
    return sortValue(value.result, date1904);
  }
  if ('hyperlink' in value) return sortValue(value.text, date1904);
  return { kind: kinds.text, order: displayText(value) };
}

const chinese = /[\u3400-\u9fff\uf900-\ufaff]|[\ud840-\ud8ff][\udc00-\udfff]/g;

/** Browsers and versions of Node order Chinese characters differently. Two private
 * characters for each of them give one order by character code, after other letters. */
function byCode(character: string): string {
  const code = character.normalize('NFC').codePointAt(0)!;
  return String.fromCharCode(0xe000 + (code >> 12), 0xe100 + (code & 0xfff));
}

/** Rank each distinct text. Comparing texts takes far longer than comparing numbers.
 *
 * The order comes from the root collation of Unicode, which every browser and Node
 * include. As documented for Excel, apostrophes and hyphens do not count. If two
 * texts differ only by hyphens, the one with fewer of them is first. */
function textRanks(values: readonly SortValue[], caseSensitive: boolean): Map<string, number> {
  const distinct = new Set<string>();
  for (const { order } of values) if (typeof order === 'string') distinct.add(order);
  const texts = Array.from(distinct, (text) => {
    const hyphens = text.split('-').length - 1;
    return { text, bare: text.replace(/['-]/g, '').replace(chinese, byCode), hyphens };
  });
  const collator = new Intl.Collator('en', { sensitivity: caseSensitive ? 'variant' : 'accent' });
  const compare = (a: (typeof texts)[number], b: (typeof texts)[number]) =>
    collator.compare(a.bare, b.bare) || a.hyphens - b.hyphens;
  texts.sort(compare);
  const ranks = new Map<string, number>();
  let rank = 0;
  texts.forEach((entry, i) => {
    if (i && compare(texts[i - 1]!, entry)) rank = i;
    ranks.set(entry.text, rank);
  });
  return ranks;
}

/** Compare two rows by their position in the list of values of one key. */
function keyOrder(values: readonly SortValue[], descending: boolean, caseSensitive: boolean) {
  const ranks = textRanks(values, caseSensitive);
  const kind = Uint8Array.from(values, (value) => value.kind);
  const order = Float64Array.from(values, ({ order }) =>
    typeof order === 'string' ? ranks.get(order)! : order,
  );
  const direction = descending ? -1 : 1;
  return (a: number, b: number): number => {
    const first = kind[a]!;
    const second = kind[b]!;
    if (first === second) return direction * (order[a]! - order[b]!);
    if (first === kinds.blank || second === kinds.blank) return first - second;
    return direction * (first - second);
  };
}

/** A visible row with cells in the range. */
interface SortedRow {
  readonly number: number;
  readonly cells: readonly Cell[];
}

/** The next position of every row that has cells in the range.
 *
 * Rows without cells have blank keys. They follow in their order, and the rows
 * with cells leave exactly their places free, so nobody has to list them. */
function destinations(
  rows: readonly SortedRow[],
  hidden: readonly number[],
  { range, keys, caseSensitive }: SortRequest,
  value: (row: SortedRow, column: number) => SortValue,
): Map<number, number> {
  const columns = keys.map(({ column, descending }) => {
    const values = rows.map((row) => value(row, column));
    return { values, compare: keyOrder(values, descending, caseSensitive) };
  });
  const hasKey = rows.map((_, i) => columns.some(({ values }) => values[i] !== blank));
  const sorted = [...rows.keys()].filter((i) => hasKey[i]);
  sorted.sort((a, b) => {
    for (const { compare } of columns) {
      const result = compare(a, b);
      if (result) return result;
    }
    return a - b;
  });
  const result = new Map<number, number>();
  // The calls below ask for ever later places.
  let passed = 0;
  const place = (index: number): number => {
    while (passed < hidden.length && hidden[passed]! <= range.top + index + passed) passed++;
    return range.top + index + passed;
  };
  sorted.forEach((i, index) => result.set(rows[i]!.number, place(index)));
  let hiddenAbove = 0;
  let sortedAbove = 0;
  rows.forEach(({ number }, i) => {
    if (hasKey[i]) {
      sortedAbove++;
      return;
    }
    while (hiddenAbove < hidden.length && hidden[hiddenAbove]! < number) hiddenAbove++;
    const index = number - range.top - hiddenAbove - sortedAbove;
    result.set(number, place(sorted.length + index));
  });
  return result;
}

/** Stage a sort completely. The returned step publishes it and cannot fail. */
export function stageRowSort(sheet: Worksheet, request: SortRequest): () => void {
  return new RowSort(sheet, request).stage();
}

class RowSort {
  readonly #sheet: Worksheet;
  readonly #request: SortRequest;
  readonly #rows: SortedRow[] = [];
  readonly #hidden: number[] = [];
  readonly #followers: Cell[] = [];
  #moves: ReadonlyMap<number, number> = new Map();

  constructor(sheet: Worksheet, request: SortRequest) {
    this.#sheet = sheet;
    this.#request = request;
  }

  #refuse(reason: string, cause?: unknown): Error {
    const { range } = this.#request.range;
    return new Error(`Cannot sort ${range}: ${reason}`, cause === undefined ? {} : { cause });
  }

  stage(): () => void {
    const { range } = this.#request;
    const tables = this.#sheet.getTables();
    const tableSorts = tables.flatMap((table) => table.prepareSort(range) ?? []);
    this.#collect();
    this.#moves = this.#order();
    const contents = this.#contents();
    const regrouped = this.#regroup();
    const edits = tableSorts.map((stage) =>
      stage(this.#sources(), (value, row, col, to) => this.#moved(value, row, col, to)),
    );
    return () => {
      for (const apply of regrouped) apply();
      for (const [number, cells] of contents) {
        const row = this.#sheet.getRow(number);
        cells.forEach((content, i) => (row.importCell(range.left + i).content = content));
      }
      for (const apply of edits) apply();
      if (regrouped.length) for (const table of tables) table.refreshFormulas();
    };
  }

  /** Any cell of the sheet can hold an array that covers the range, or a link to a formula in it. */
  #collect(): void {
    const { range } = this.#request;
    for (const row of this.#sheet.allocatedRows()) {
      const inside = row.number >= range.top && row.number <= range.bottom;
      const cells: Cell[] = [];
      for (const cell of row.storedCells()) {
        const value = cell.storedFormula;
        if (value && isFormulaFollower(value)) this.#followers.push(cell);
        else if (value?.shareType === 'array' && Range.parse(value.ref!).intersects(range))
          throw this.#refuse(`the array formula in ${cell.address} covers ${value.ref}`);
        if (!inside || cell.col < range.left || cell.col > range.right) continue;
        if (cell.hasMergeLinks) throw this.#refuse(`unmerge ${cell.address} first`);
        cells.push(cell);
      }
      if (!inside) continue;
      // A sort in Excel leaves the cells of hidden rows alone, as a filter needs it.
      if (row.hidden) this.#hidden.push(row.number);
      else if (cells.length) this.#rows.push({ number: row.number, cells });
    }
  }

  #order(): Map<number, number> {
    const { date1904 } = this.#sheet.workbook.properties;
    return destinations(this.#rows, this.#hidden, this.#request, ({ cells }, column) => {
      const cell = cells.find(({ col }) => col === column);
      if (!cell) return blank;
      try {
        return sortValue(cell.valueSnapshot, date1904);
      } catch (cause) {
        throw this.#refuse(`${cell.address} has no place in the order. ${reason(cause)}`, cause);
      }
    });
  }

  /** The next row of a cell, or its own row if it does not move. */
  #destination(row: number, col: number): number {
    const { left, right } = this.#request.range;
    return left <= col && col <= right ? (this.#moves.get(row) ?? row) : row;
  }

  /** What each row gets, by its position in the range. */
  #contents(): Map<number, CellContent[]> {
    const { left } = this.#request.range;
    const contents = new Map<number, CellContent[]>();
    const moving = this.#rows.filter(({ number }) => this.#moves.get(number) !== number);
    for (const { number, cells } of moving) {
      const to = this.#moves.get(number)!;
      const staged: CellContent[] = [];
      for (const cell of cells) {
        const { content } = cell;
        const value = this.#moved(content.value, number, cell.col, to);
        staged[cell.col - left] = value === content.value ? content : { ...content, value };
      }
      contents.set(to, staged);
    }
    // An address that nothing moves to looks like an unused one.
    for (const { number, cells } of moving) {
      let staged = contents.get(number);
      if (!staged) contents.set(number, (staged = []));
      for (const { col } of cells)
        staged[col - left] ??= Cell.blankContent(
          this.#sheet.getRow(number),
          this.#sheet.existingColumn(col),
        );
    }
    return contents;
  }

  // The expression of a formula, also if it belongs to a shared group.
  #expression(value: GroupedFormula, row: number, col: number): string {
    if (!isFormulaFollower(value)) return value.formula;
    const source = this.#sheet.formulaSource(value.sharedFormula);
    if (!source) throw new Error(`Invalid shared formula master ${value.sharedFormula}`);
    return translateFormula(source.formula, row - source.row, col - source.col);
  }

  // Excel adjusts a sorted formula like a copy, except for references with a sheet name.
  #moved(value: StoredCellValue, row: number, col: number, to: number): StoredCellValue {
    if (row === to || !value || typeof value !== 'object') return value;
    if (!isFormulaFollower(value) && !isFormulaMaster(value)) return value;
    try {
      const formula = this.#expression(value, row, col);
      const next = translateFormula(formula, to - row, 0, true);
      if (next.split('#REF!').length > formula.split('#REF!').length)
        throw new Error('A reference would leave the worksheet');
      if (next === value.formula && !('ref' in value) && !('sharedFormula' in value)) return value;
      checkFormula(next);
      return Object.freeze(ungroupedFormula(value, next));
    } catch (cause) {
      const { tl } = new Range(row, col, row, col);
      throw this.#refuse(`the formula in ${tl} cannot move. ${reason(cause)}`, cause);
    }
  }

  /** A moved cell gets a formula of its own, and so do the cells that its group leaves behind. */
  #regroup(): (() => void)[] {
    const updates: (() => void)[] = [];
    for (const cell of this.#followers) {
      const value = cell.storedFormula!;
      if (!isFormulaFollower(value) || this.#destination(cell.row, cell.col) !== cell.row) continue;
      const master = parseAddress(value.sharedFormula);
      if (this.#destination(master.row, master.col) === master.row) continue;
      const formula = this.#expression(value, cell.row, cell.col);
      updates.push(cell.prepareValue(ungroupedFormula(value, formula)));
    }
    return updates;
  }

  /** The former row of every row in the range. Those without cells fill the remaining places. */
  #sources(): number[] {
    const { top, bottom } = this.#request.range;
    const source = new Map(this.#hidden.map((row) => [row, row]));
    for (const [from, to] of this.#moves) source.set(to, from);
    const listed = new Set(source.values());
    let empty = top;
    return Array.from({ length: bottom - top + 1 }, (_, i) => {
      const from = source.get(top + i);
      if (from !== undefined) return from;
      while (listed.has(empty)) empty++;
      return empty++;
    });
  }
}
