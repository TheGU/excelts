import { combineDefaults } from '../core/axis.js';
import { spanCoverage, type Range } from '../core/range.js';
import type { Row } from '../core/row.js';
import { hasStyle, type CellStyle } from '../core/style.js';
import type { Worksheet } from '../core/worksheet.js';
import type { Styles } from './styles.js';

type Band = { range: Range; shared: number } | { range: Range; firstColumn: number };

// A cursor is private to one ascending export. The second cursor below only
// advances on styled rows, so even a million blank markers skip those ranges.
function sweep(bands: Band[]) {
  bands.sort((a, b) => a.range.top - b.range.top);
  const active = new Set<Band>();
  let next = 0;
  return (number: number) => {
    while (next < bands.length && bands[next]!.range.top <= number) active.add(bands[next++]!);
    for (const band of active) if (band.range.bottom < number) active.delete(band);
    return active;
  };
}

function lowerBound(numbers: readonly number[], left: number) {
  let low = 0,
    high = numbers.length;
  while (low < high) {
    const mid = (low + high) >>> 1;
    if (numbers[mid]! < left) low = mid + 1;
    else high = mid;
  }
  return low;
}

// A shared style covers the whole rectangle. Independent positions inherit
// formatted columns and any defaults on stored rows. Explicit cells always win.
export function implicitStyles(
  sheet: Worksheet,
  styles: Styles,
  first: number,
  last: number,
  preserveBlanks: boolean,
) {
  const spans = preserveBlanks ? sheet.clearedRowSpans() : [];
  const bands: Band[] = [],
    rowOnly: Band[] = [];
  const columns = new Map<number, { style: CellStyle; index: number }>();
  let numbers: number[] | undefined;
  if (styles.useStyles) {
    for (const { range, anchor, editor } of sheet.implicitStyleRanges(first, last)) {
      if (editor && anchor) {
        const shared = styles.followerIndex(anchor, editor.identity, editor.snapshot);
        if (!shared) continue;
        bands.push({ range, shared });
      } else {
        if (!numbers) {
          for (const column of sheet.storedColumns()) {
            const format = column.styleSnapshot;
            const index = styles.indexOf(format, false);
            if (index) columns.set(column.number, { style: format, index });
          }
          numbers = [...columns.keys()];
        }
        const firstColumn = lowerBound(numbers, range.left);
        const band = { range, firstColumn };
        if (firstColumn === numbers.length || numbers[firstColumn]! > range.right) {
          rowOnly.push(band);
          continue;
        }
        bands.push(band);
      }
      spans.push({ start: range.top, end: range.bottom });
    }
  }
  const allRows = sweep(bands),
    styledRows = sweep(rowOnly);
  const formatted = numbers ?? [];

  function cells(number: number, row: Row | undefined) {
    if (!bands.length && (!row || !rowOnly.length)) return undefined;
    let projected: Map<number, number> | undefined;
    function add(col: number, index: number) {
      if (!index || row?.storedCell(col)) return;
      styles.countImplicitCell();
      (projected ??= new Map()).set(col, index);
    }
    const defaults = numbers && row?.styleSnapshot;
    const base = defaults && hasStyle(defaults) ? styles.indexOf(defaults, false) : 0;
    function project(band: Band) {
      const { left, right } = band.range;
      if ('shared' in band) {
        for (let col = left; col <= right; col++) add(col, band.shared);
      } else if (base && defaults) {
        for (let col = left; col <= right; col++) {
          const column = columns.get(col);
          add(col, column ? styles.indexOf(combineDefaults(defaults, column.style), false) : base);
        }
      } else {
        for (let i = band.firstColumn; i < formatted.length && formatted[i]! <= right; i++) {
          const col = formatted[i]!;
          add(col, columns.get(col)!.index);
        }
      }
    }
    for (const band of allRows(number)) project(band);
    if (base) for (const band of styledRows(number)) project(band);
    return projected;
  }

  return { spans: spanCoverage(spans).spans, cells };
}
