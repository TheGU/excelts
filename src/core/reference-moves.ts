import { MAX_COLUMNS, MAX_ROWS } from './address.js';
import { MAX_FORMULA } from './value.js';
import { pointText, rewriteReferences, type ReferencePoint } from './references.js';
import { netSplice, spliceSpan, type GridSplice } from './splice.js';

/** Takes a formula, and whether it belongs to the edited sheet. */
export type ReferenceMoves = (formula: string, own: boolean) => string;

/** Move references as Excel does when rows or columns are inserted or deleted. Only a
 * registered sheet has a name that other references can use. */
export function referenceMoves(sheet: string | undefined, splice: GridSplice): ReferenceMoves {
  const lines = netSplice(splice);
  const rows = lines.axis === 'row';
  const max = rows ? MAX_ROWS : MAX_COLUMNS;
  const name = sheet?.toLowerCase();
  // Few formulas have a sheet name that no other one has.
  const names = new Map<string, boolean>();
  const edited = (text: string) => {
    let match = names.get(text);
    if (match === undefined) {
      const plain = text.startsWith("'") ? text.slice(1, -1).replaceAll("''", "'") : text;
      names.set(text, (match = plain.toLowerCase() === name));
    }
    return match;
  };
  const at = (point: ReferencePoint, line: number) =>
    rows ? pointText(point, line, point.col) : pointText(point, point.row, line);

  return (formula, own) => {
    const next = rewriteReferences(formula, (reference) => {
      const { kind, first, last } = reference;
      if (kind !== 'cell' && kind !== lines.axis) return undefined;
      if (reference.sheet === undefined ? !own : !edited(reference.sheet)) return undefined;
      const start = rows ? first.row : first.col;
      if (!last) {
        const span = spliceSpan(start, start, lines);
        if (!span || span[0] > max) return '#REF!';
        return span[0] === start ? undefined : at(first, span[0]);
      }
      const end = rows ? last.row : last.col;
      const [top, bottom] = start <= end ? [start, end] : [end, start];
      // Every row or column of the sheet stays every one of them.
      if (top === 1 && bottom === max) return undefined;
      const span = spliceSpan(top, bottom, lines);
      if (!span || span[0] > max) return '#REF!';
      const lo = span[0];
      const hi = Math.min(span[1], max);
      if (lo === top && hi === bottom) return undefined;
      const [from, to] = start <= end ? [lo, hi] : [hi, lo];
      return at(first, from) + formula.slice(first.end, last.start) + at(last, to);
    });
    if (next !== formula && next.length > MAX_FORMULA)
      throw new RangeError(
        `The edit would make a formula longer than ${MAX_FORMULA} characters: ${formula.slice(0, 40)}…`,
      );
    return next;
  };
}
