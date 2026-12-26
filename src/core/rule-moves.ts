import { MAX_COLUMNS, MAX_ROWS } from './address.js';
import { Range } from './range.js';
import { movedFormula, type ReferenceMoves } from './reference-moves.js';
import { pointText, rewriteReferences, type Reference, type ReferencePoint } from './references.js';
import { moveRange, moveSpan, type GridSplice } from './splice.js';

export interface RuleCell {
  readonly row: number;
  readonly col: number;
}

/** The cell that the relative references of a rule count from. The file format does
 * not say which of several areas counts. LibreOffice takes the first column, then
 * the first row. */
export function ruleCell(areas: readonly Range[]): RuleCell {
  let { top: row, left: col } = areas[0]!;
  for (const { top, left } of areas)
    if (left < col || (left === col && top < row)) [row, col] = [top, left];
  return { row, col };
}

/** The cells of a rule that still share one text for each formula. */
export interface RulePart {
  readonly areas: readonly Range[];
  /** The cell that the formulas count from. */
  readonly cell: RuleCell;
  readonly formulas: readonly string[];
}

/** One end of a reference on the edited axis: a fixed line, or the distance from the
 * line of the cell. */
interface End {
  readonly fixed: boolean;
  readonly at: number;
}
interface Target {
  readonly reference: Reference;
  /** The reference is about the edited sheet. */
  readonly affected: boolean;
  /** One cell in the same column if rows are edited, and the other way round. */
  readonly self: boolean;
  /** Empty for whole rows if columns are edited, and the other way round. */
  readonly ends: readonly End[];
}
/** Where each target leads after the edit, seen from the new line of a cell. Null is
 * a lost reference. */
type Places = readonly (readonly number[] | null)[];
interface Band {
  readonly places: Places;
  readonly areas: Range[];
}

/** Moves the formulas of a rule that covers many cells. Excel keeps the references of
 * each cell, but a rule has only one text. Cells that no longer agree need a rule of
 * their own. */
export class RuleMoves {
  readonly #lines: GridSplice;
  readonly #rows: boolean;
  readonly #max: number;
  readonly #own: boolean;
  readonly #formulas: readonly string[];
  readonly #cell: RuleCell;
  readonly #targets: readonly (readonly Target[])[];

  constructor(formulas: readonly string[], cell: RuleCell, moves: ReferenceMoves, own: boolean) {
    this.#lines = moves.lines;
    this.#rows = moves.lines.axis === 'row';
    this.#max = this.#rows ? MAX_ROWS : MAX_COLUMNS;
    this.#own = own;
    this.#formulas = formulas;
    this.#cell = cell;
    const across = this.#rows ? 'column' : 'row';
    const line = this.#line(cell);
    const end = (point: ReferencePoint): End => {
      const fixed = this.#rows ? point.fixedRow : point.fixedCol;
      return { fixed, at: fixed ? this.#line(point) : this.#distance(this.#line(point) - line) };
    };
    this.#targets = formulas.map((formula) => {
      const targets: Target[] = [];
      rewriteReferences(formula, (reference) => {
        const { first, last } = reference;
        targets.push({
          reference,
          affected: moves.affects(reference, own),
          self: !last && (this.#rows ? first.col === cell.col : first.row === cell.row),
          ends: reference.kind === across ? [] : last ? [end(first), end(last)] : [end(first)],
        });
        return undefined;
      });
      return targets;
    });
  }

  /** The areas and formulas after the edit, or undefined if both stay. A rule about its
   * whole range never splits. Its formulas then count from its first cell. */
  parts(areas: readonly Range[], split: boolean): RulePart[] | undefined {
    const all = this.#targets.flat();
    const moved = this.#own ? areas.flatMap((range) => moveRange(range, this.#lines) ?? []) : areas;
    const same = moved.length === areas.length && moved.every((range, i) => range === areas[i]);
    if (same && !all.some((target) => target.affected || (this.#own && target.ends.length)))
      return undefined;
    if (!moved.length) return [];
    const bands = this.#bands(areas, all);
    if (bands.length === 1 || !split) {
      const cell = ruleCell(moved);
      const band = bands.find((item) =>
        item.areas.some((area) => area.contains(cell.row, cell.col)),
      )!;
      const kept = band.places.every((place, i) =>
        place?.every((at, n) => at === all[i]!.ends[n]!.at),
      );
      if (same && kept) return undefined;
      return [{ areas: moved, cell, formulas: this.#texts(band.places, cell) }];
    }
    return bands.map((band) => {
      const cell = ruleCell(band.areas);
      return { areas: band.areas, cell, formulas: this.#texts(band.places, cell) };
    });
  }

  /** The formulas of one cell whose content moves to another cell. */
  follow(from: RuleCell, to: RuleCell): readonly string[] {
    const next = this.#line(to);
    const places = this.#targets
      .flat()
      .map((target) => this.#place(target, this.#line(from), next));
    return this.#texts(places, to);
  }

  #line({ row, col }: RuleCell): number {
    return this.#rows ? row : col;
  }
  // References that would leave the sheet continue at its other side, so the distance
  // to the row above the first row can be written as one to the last row.
  #distance(value: number): number {
    const half = this.#max / 2;
    return value > half ? value - this.#max : value <= -half ? value + this.#max : value;
  }

  #place({ affected, self, ends }: Target, line: number, next: number): readonly number[] | null {
    if (!ends.length) return [];
    const at = ends.map((end) => (end.fixed ? end.at : line + end.at));
    if (at.some((value) => value < 1 || value > this.#max)) {
      // No cell is meant. Keep the distance.
      const { start } = this.#lines;
      return ends.map((end) =>
        end.fixed && affected ? (moveSpan(end.at, end.at, this.#lines)?.[0] ?? start) : end.at,
      );
    }
    const lo = Math.min(...at);
    const hi = Math.max(...at);
    let span: readonly [number, number] | undefined = [lo, hi];
    if (affected) {
      span = moveSpan(lo, hi, this.#lines);
      // The content of a deleted cell that lives on elsewhere refers to itself.
      if (!span && self && lo === line && this.#own) span = [next, next];
    }
    if (!span) return null;
    const [first, last] = span;
    return ends.map((end, i) => {
      const value = at[i] === lo ? first : last;
      return end.fixed ? value : this.#distance(value - next);
    });
  }

  /** The lines where the text of a formula can change. Between two of them all cells
   * agree, so a rule for a whole column needs no visit of its cells. */
  #cuts(targets: readonly Target[], from: number, to: number): number[] {
    const { start, remove, insert } = this.#lines;
    const max = this.#max;
    const after = start + remove;
    const cuts = new Set<number>();
    const add = (...lines: number[]) => {
      for (const line of lines) if (line > from && line <= to) cuts.add(line);
    };
    if (this.#own) add(start, after);
    // Lines that the edit deletes or pushes over the edge.
    const lost: [first: number, last: number] = remove
      ? [start, after - 1]
      : [max - insert + 1, max];
    for (const { affected, ends } of targets) {
      for (const [i, end] of ends.entries()) {
        if (end.fixed) continue;
        const { at } = end;
        const other = ends[1 - i];
        add(1 - at, max + 1 - at);
        // A range from the first line to the last one always covers every line.
        if (other) add(2 - at, max - at);
        if (!affected) continue;
        add(start - at, after - at, lost[0] - at);
        if (!other) continue;
        // The end stays at the edit while the cells move on, so each line differs. If
        // the other end is lost as well, so is the reference.
        const [first, last] = lost.map(
          (line) => line - (other.fixed ? 0 : other.at),
        ) as typeof lost;
        const stop = Math.min(lost[1] - at, to);
        for (let line = Math.max(lost[0] - at, from); line <= stop; line++) {
          if (other.fixed ? other.at >= first && other.at <= last : line >= first && line <= last) {
            if (other.fixed) break;
            line = last;
          } else add(line);
        }
      }
    }
    return [...cuts].sort((a, b) => a - b);
  }

  #bands(areas: readonly Range[], targets: readonly Target[]): Band[] {
    const { start, remove, insert } = this.#lines;
    const own = this.#own;
    const max = this.#max;
    const spans = areas.map(({ top, left, bottom, right }) =>
      this.#rows ? ([top, bottom] as const) : ([left, right] as const),
    );
    let from = max;
    let to = 1;
    for (const [first, last] of spans) {
      from = Math.min(from, first);
      to = Math.max(to, last);
    }
    const cuts = this.#cuts(targets, from, to);
    const bands = new Map<string, Band>();
    const known = new Map<number, Band>();
    const bandAt = (index: number, line: number, next: number) => {
      let band = known.get(index);
      if (!band) {
        const places = targets.map((target) => this.#place(target, line, next));
        const key = places.map((place) => place?.join() ?? '#').join(';');
        band = bands.get(key);
        if (!band) bands.set(key, (band = { places, areas: [] }));
        known.set(index, band);
      }
      return band;
    };
    const shift = (line: number) => (own && line >= start ? line + insert - remove : line);

    for (const [i, [first, last]] of spans.entries()) {
      const whole = own && first === 1 && last === max;
      const pieces: { band: Band; lo: number; hi: number }[] = [];
      let index = firstAfter(cuts, first);
      for (let line = first; line <= last; index++) {
        const end = Math.min(last, (cuts[index] ?? Infinity) - 1);
        const deleted = own && line >= start && line < start + remove;
        const lo = shift(line);
        // Inserted lines take the formula of the line above them, as a copied format does.
        const grown = own && insert && end === start - 1 && last >= start;
        const hi = Math.min(max, shift(end) + (grown ? insert : 0));
        if (!deleted && lo <= max) {
          const band = bandAt(index, line, lo);
          const former = pieces.at(-1);
          if (former?.band === band && former.hi + 1 === lo) former.hi = hi;
          else pieces.push({ band, lo, hi });
        }
        line = end + 1;
      }
      if (whole) {
        if (!pieces.length) pieces.push({ band: bandAt(-1, 1, 1), lo: 1, hi: max });
        pieces[0]!.lo = 1;
        pieces.at(-1)!.hi = max;
      }
      const { top, left, bottom, right } = areas[i]!;
      for (const { band, lo, hi } of pieces)
        band.areas.push(
          this.#rows ? new Range(lo, left, hi, right) : new Range(top, lo, bottom, hi),
        );
    }
    return [...bands.values()].filter((band) => band.areas.length);
  }

  #texts(places: Places, cell: RuleCell): readonly string[] {
    let index = 0;
    return this.#formulas.map((formula, i) => {
      let out = '';
      let copied = 0;
      for (const { reference } of this.#targets[i]!) {
        const text = this.#text(formula, reference, places[index++]!, cell);
        if (text === undefined) continue;
        out += formula.slice(copied, reference.start) + text;
        copied = reference.end;
      }
      return copied ? movedFormula(formula, out + formula.slice(copied)) : formula;
    });
  }

  #text(formula: string, reference: Reference, place: Places[number], cell: RuleCell) {
    if (!place) return '#REF!';
    const { first, last } = reference;
    const at = (point: ReferencePoint, line: number | undefined): RuleCell => {
      const shifted = (value: number, fixed: boolean, by: number, max: number) =>
        !value || fixed ? value : ((value + by - 1 + max) % max) + 1;
      const row = shifted(point.row, point.fixedRow, cell.row - this.#cell.row, MAX_ROWS);
      const col = shifted(point.col, point.fixedCol, cell.col - this.#cell.col, MAX_COLUMNS);
      if (line === undefined) return { row, col };
      const next = (this.#rows ? point.fixedRow : point.fixedCol)
        ? line
        : ((this.#line(cell) + line - 1 + this.#max) % this.#max) + 1;
      return this.#rows ? { row: next, col } : { row, col: next };
    };
    const changed = (point: ReferencePoint, next: RuleCell) =>
      point.row !== next.row || point.col !== next.col;
    const from = at(first, place[0]);
    const to = last && at(last, place[1]);
    if (!changed(first, from) && !(last && changed(last, to!))) return undefined;
    const text = pointText(first, from.row, from.col);
    return last
      ? text + formula.slice(first.end, last.start) + pointText(last, to!.row, to!.col)
      : text;
  }
}

/** The index of the first cut behind this line. */
function firstAfter(cuts: readonly number[], line: number): number {
  let low = 0;
  let high = cuts.length;
  while (low < high) {
    const mid = (low + high) >> 1;
    if (cuts[mid]! <= line) low = mid + 1;
    else high = mid;
  }
  return low;
}
