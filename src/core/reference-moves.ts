import { chartReference } from './chart-options.js';
import { MAX_FORMULA } from './value.js';
import { pointText, rewriteReferences, type Reference, type ReferencePoint } from './references.js';
import { moveSpan, netSplice, type GridSplice } from './splice.js';

/** Moves references as Excel does when rows or columns are inserted or deleted. */
export class ReferenceMoves {
  /** The lines that the edit really adds or removes. */
  readonly lines: GridSplice;
  readonly #sheet: string | undefined;
  // Few formulas have a sheet name that no other one has.
  readonly #names = new Map<string, boolean>();

  /** Only a registered sheet has a name that other references can use. */
  constructor(sheet: string | undefined, splice: GridSplice) {
    this.#sheet = sheet?.toLowerCase();
    this.lines = netSplice(splice);
  }

  /** Whether a plain name is that of the edited sheet. */
  isEdited(name: string): boolean {
    return name.toLowerCase() === this.#sheet;
  }

  /** Whether the reference is about the edited sheet. A formula in that sheet is its own. */
  affects({ sheet }: Reference, own: boolean): boolean {
    if (sheet === undefined) return own;
    let match = this.#names.get(sheet);
    if (match === undefined) {
      const plain = sheet.startsWith("'") ? sheet.slice(1, -1).replaceAll("''", "'") : sheet;
      this.#names.set(sheet, (match = this.isEdited(plain)));
    }
    return match;
  }

  formula(formula: string, own: boolean): string {
    const { axis } = this.lines;
    const rows = axis === 'row';
    const at = (point: ReferencePoint, line: number) =>
      rows ? pointText(point, line, point.col) : pointText(point, point.row, line);
    const next = rewriteReferences(formula, (reference) => {
      const { kind, first, last } = reference;
      if ((kind !== 'cell' && kind !== axis) || !this.affects(reference, own)) return undefined;
      const start = rows ? first.row : first.col;
      const end = last ? (rows ? last.row : last.col) : start;
      const [top, bottom] = start <= end ? [start, end] : [end, start];
      const span = moveSpan(top, bottom, this.lines);
      if (!span) return '#REF!';
      const [lo, hi] = span;
      if (lo === top && hi === bottom) return undefined;
      if (!last) return at(first, lo);
      const [from, to] = start <= end ? [lo, hi] : [hi, lo];
      return at(first, from) + formula.slice(first.end, last.start) + at(last, to);
    });
    return movedFormula(formula, next);
  }

  /** The cells that a new chart names, or undefined if all of them are deleted. */
  cells(reference: string, own: boolean): string | undefined {
    const { sheetName } = chartReference(reference);
    if (sheetName === undefined ? !own : !this.isEdited(sheetName)) return reference;
    // Unlike a formula, it can name a sheet with spaces without quotes, and either corner can.
    const corners = reference.replace(/[^:]*!/g, '');
    const moved = this.formula(corners, true);
    if (moved === corners) return reference;
    return moved === '#REF!' ? undefined : (/[^:]*!/.exec(reference)?.[0] ?? '') + moved;
  }
}

/** Refuse a formula that an edit makes too long. */
export function movedFormula(formula: string, next: string): string {
  if (next !== formula && next.length > MAX_FORMULA)
    throw new RangeError(
      `The edit would make a formula longer than ${MAX_FORMULA} characters: ${formula.slice(0, 40)}…`,
    );
  return next;
}
