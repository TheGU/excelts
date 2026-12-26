import type { Cell } from './cell.js';
import { Range } from './range.js';
import { spliceRectangle, type GridSplice } from './splice.js';
import { translateFormula } from './translate.js';
import { parseAddress } from './address.js';
import {
  isFormulaFollower,
  type CellFormulaValue,
  type CellSharedFormulaValue,
  type CellValue,
} from './value.js';

export type GroupedFormula = CellFormulaValue | (CellSharedFormulaValue & { formula?: never });

type Fate = 'kept' | 'moved' | 'removed';

// The master of a group before the edit, resolved once for all its followers.
interface Origin {
  readonly row: number;
  readonly col: number;
  readonly fate: Fate;
  /** The master's address if it moves together with its followers. */
  readonly next: string;
  formula?: string;
  /** The formula with its references after the edit. */
  moved?: string;
  ref?: Range | undefined;
}

// Separate the expression and its group from the cached result and link.
function parts(value: GroupedFormula) {
  const { formula, sharedFormula, ref, shareType, dynamic, ...cache } = value as CellFormulaValue &
    Partial<CellSharedFormulaValue>;
  return { group: { formula, sharedFormula, ref, shareType, dynamic }, cache };
}

/** An ordinary formula with the cache and link of a grouped one. */
export function ungroupedFormula(value: GroupedFormula, formula: string): CellFormulaValue {
  return { ...parts(value).cache, formula };
}

/** A follower with the cache and link of its master. */
export function sharedFollower(value: CellFormulaValue, address: string): CellSharedFormulaValue {
  return { ...parts(value).cache, sharedFormula: address };
}

/** Replace the expression, link and range of a record with those of another one. */
export function regroupedFormula(value: GroupedFormula, source: GroupedFormula): GroupedFormula {
  const group = Object.entries(parts(source).group).filter(([, field]) => field !== undefined);
  return { ...parts(value).cache, ...Object.fromEntries(group) } as GroupedFormula;
}

/** The shared groups that lose their master when a merge or a fill covers its cell. */
export class CoveredGroups {
  readonly #masters = new Map<string, { cell: Cell; formula: string }>();
  readonly #covered: Range;
  /** Bounds of every group. One scan finds all their followers. */
  readonly reach: Range | undefined;

  /** The first cell of a merge keeps its value. */
  constructor(cells: Iterable<Cell>, covered: Range, kept?: string) {
    this.#covered = covered;
    for (const cell of cells) {
      const value = cell.storedFormula;
      if (!value || isFormulaFollower(value) || cell.address === kept) continue;
      if (value.shareType === 'array' || !value.ref) continue;
      const group = Range.parse(value.ref);
      // No follower can be left outside.
      if (covered.contains(group.tl) && covered.contains(group.br)) continue;
      this.#masters.set(cell.address, { cell, formula: value.formula });
      const reach = this.reach ?? group;
      this.reach = new Range(
        Math.min(reach.top, group.top),
        Math.min(reach.left, group.left),
        Math.max(reach.bottom, group.bottom),
        Math.max(reach.right, group.right),
      );
    }
  }

  /** The expression that a remaining follower needs instead of its link. */
  ownFormula(cell: Cell): CellFormulaValue | undefined {
    const value = cell.storedFormula;
    if (!value || !isFormulaFollower(value)) return undefined;
    const master = this.#masters.get(value.sharedFormula);
    if (!master || this.#covered.contains(cell.row, cell.col)) return undefined;
    const { row, col } = master.cell;
    return ungroupedFormula(
      value,
      translateFormula(master.formula, cell.row - row, cell.col - col),
    );
  }
}

/** Carry shared and array formulas through one edit of the grid.
 *
 * Followers keep their link while the master stays in place, and move with it
 * otherwise. When a group comes apart, each remaining cell gets an ordinary
 * formula, translated from the master to the position after the edit.
 *
 * If the workbook adjusts references, each cell keeps the references that it had.
 * A follower keeps its link only if the master's formula still gives them. */
export class FormulaEdits {
  readonly #splice: GridSplice;
  readonly #move: ((formula: string) => string) | undefined;
  readonly #after: number;
  readonly #delta: number;
  readonly #origins = new Map<string, Origin>();
  /** At least one group moves, comes apart or changes its range. */
  changed = false;
  // Cells that stay in place, with a new range or without their group.
  readonly #updates: (() => void)[] = [];

  constructor(splice: GridSplice, move?: (formula: string) => string) {
    this.#splice = splice;
    this.#move = move;
    this.#after = splice.start + splice.remove;
    this.#delta = splice.insert - splice.remove;
  }

  #fate(row: number, col: number): Fate {
    const { axis, start, onlyRow } = this.#splice;
    if (onlyRow !== undefined && row !== onlyRow) return 'kept';
    const position = axis === 'row' ? row : col;
    if (position < start) return 'kept';
    if (position < this.#after) return 'removed';
    return this.#delta ? 'moved' : 'kept';
  }

  #offset(range: Range): Range {
    return this.#splice.axis === 'row'
      ? range.offset(this.#delta, 0)
      : range.offset(0, this.#delta);
  }

  #origin(address: string): Origin {
    let origin = this.#origins.get(address);
    if (!origin) {
      const { row, col } = parseAddress(address);
      const fate = this.#fate(row, col);
      const next = fate === 'moved' ? this.#offset(new Range(row, col, row, col)).tl : address;
      this.#origins.set(address, (origin = { row, col, fate, next }));
    }
    return origin;
  }

  /** Validate a grouped formula and stage its change if the cell stays in place. */
  check(cell: Cell): void {
    const value = cell.storedFormula;
    if (!value) return;
    if (isFormulaFollower(value)) return this.#checkFollower(cell, value);
    const ref = value.ref && this.#checkMaster(cell, value, Range.parse(value.ref));
    if (this.#fate(cell.row, cell.col) !== 'kept') return;
    const formula = this.#moved(value.formula);
    if (ref || formula !== value.formula)
      this.#update(cell, { ...value, formula, ...(ref && { ref }) });
  }

  #moved(formula: string): string {
    return this.#move ? this.#move(formula) : formula;
  }

  #checkFollower(cell: Cell, value: CellSharedFormulaValue): void {
    const address = value.sharedFormula;
    const origin = this.#origin(address);
    const fate = this.#fate(cell.row, cell.col);
    if (origin.fate === 'kept' && fate === 'kept') {
      const formula = this.#move && this.#ownFormula(cell, origin, address);
      if (formula !== undefined) this.#update(cell, ungroupedFormula(value, formula));
      return;
    }
    this.changed = true;
    // Validate links even for cells about to be removed.
    if (origin.formula === undefined) {
      const master = cell.worksheet.checkedFormulaMaster(cell, address);
      origin.formula = master.origin.formula!;
      origin.ref = master.ref === undefined ? undefined : Range.parse(master.ref);
    } else if (cell.row < origin.row || cell.col < origin.col)
      throw new Error('Invalid shared formula master at ' + cell.address);
    if (origin.ref && !origin.ref.containsEx(cell))
      throw new Error('Shared formula outside its declared range');
    if (fate === 'kept')
      this.#update(cell, this.#ungrouped(value, origin, cell, cell.row, cell.col));
  }

  /** The next range of a master that stays in place, if it changes. */
  #checkMaster(cell: Cell, value: CellFormulaValue, range: Range): string | undefined {
    const { axis, start, remove, insert, onlyRow } = this.#splice;
    const fate = this.#fate(cell.row, cell.col);
    const [first, last] = axis === 'row' ? [range.top, range.bottom] : [range.left, range.right];
    const local = onlyRow !== undefined;
    // Replacing equal numbers of lines leaves every later one in place.
    const affected =
      (!local || (range.top <= onlyRow && range.bottom >= onlyRow)) &&
      last >= start &&
      (remove !== insert || first < this.#after);
    if (!affected && fate === 'kept') return undefined;
    this.changed = true;
    if (range.tl !== cell.address) throw new Error('Invalid formula group origin');
    const tall = local && range.top !== range.bottom;
    if (value.shareType === 'array') {
      const whole = first >= this.#after || (first >= start && last < this.#after);
      if (tall || !whole)
        throw new Error(`Cannot change part of the array formula group ${value.ref}`);
      // Followers can be absent, so check even the unallocated corner.
      if (fate === 'moved') this.#offset(range);
      return undefined;
    }
    if (tall) return undefined;
    if (fate === 'moved') this.#offset(range);
    if (fate !== 'kept') return undefined;
    const next = spliceRectangle(range, this.#splice)!;
    return next === range ? undefined : next.range;
  }

  #update(cell: Cell, value: CellValue): void {
    this.changed = true;
    const former = cell.storedFormula;
    const apply = cell.prepareValue(value);
    // A getter of an inserted row can have assigned another value since.
    this.#updates.push(() => {
      if (!this.#move || cell.storedFormula === former) apply();
    });
  }

  #ungrouped(
    stored: GroupedFormula,
    origin: Origin,
    cell: Cell,
    row: number,
    col: number,
  ): CellFormulaValue {
    // References that move belong to the former position of the cell.
    if (this.#move) ({ row, col } = cell);
    const formula = translateFormula(origin.formula!, row - origin.row, col - origin.col);
    return ungroupedFormula(stored, this.#moved(formula));
  }

  /** The formula of a follower that its master no longer gives. Both stay in place or
   * move, or only the follower does. */
  #ownFormula(cell: Cell, origin: Origin, address: string, delta = 0): string | undefined {
    const formula = origin.formula ?? cell.worksheet.formulaSource(address)?.formula;
    // A link without a master has no formula to move.
    if (formula === undefined) return undefined;
    origin.formula = formula;
    origin.moved ??= this.#moved(formula);
    const rows = cell.row - origin.row;
    const cols = cell.col - origin.col;
    const own = this.#moved(translateFormula(formula, rows, cols));
    const byRow = this.#splice.axis === 'row';
    const linked = translateFormula(
      origin.moved,
      byRow ? rows + delta : rows,
      byRow ? cols : cols + delta,
    );
    return own === linked ? undefined : own;
  }

  /** The formula of a checked cell at its next position. The cell moves with
   * the grid, or the master of a merge passes its value to a remaining cell. */
  value(cell: Cell, stored: GroupedFormula, row: number, col: number): CellValue {
    const { onlyRow } = this.#splice;
    const moved = this.#fate(cell.row, cell.col) === 'moved';
    if (isFormulaFollower(stored)) {
      const origin = this.#origin(stored.sharedFormula);
      // One row can leave a taller group. The other rows still use the master.
      const leaves =
        onlyRow !== undefined &&
        (origin.row !== onlyRow || (origin.ref && origin.ref.top !== origin.ref.bottom));
      if (!moved || origin.fate === 'removed' || (origin.fate === 'kept' && leaves))
        return this.#ungrouped(stored, origin, cell, row, col);
      const own =
        this.#move &&
        this.#ownFormula(
          cell,
          origin,
          stored.sharedFormula,
          origin.fate === 'kept' ? this.#delta : 0,
        );
      if (own !== undefined) return ungroupedFormula(stored, own);
      return { ...stored, sharedFormula: origin.next };
    }
    if (this.#move) stored = { ...stored, formula: this.#move(stored.formula) };
    if (!stored.ref) return stored;
    const range = Range.parse(stored.ref);
    if (stored.shareType !== 'array') {
      if (!moved)
        return ungroupedFormula(
          stored,
          this.#move
            ? stored.formula
            : translateFormula(stored.formula, row - cell.row, col - cell.col),
        );
      if (onlyRow !== undefined && range.top !== range.bottom)
        return ungroupedFormula(stored, stored.formula);
    }
    return { ...stored, ref: range.offset(row - cell.row, col - cell.col).range };
  }

  /** The caller has validated the whole edit. These assignments cannot fail. */
  publish(): void {
    for (const apply of this.#updates) apply();
  }
}
