import { Range } from './range.js';

// Splitting along the clipped edges leaves at most four disjoint rectangles.
export function subtract(source: Range, cut: Range): Range[] {
  if (!source.intersects(cut)) return [source];
  const { top, left, bottom, right } = source;
  const start = Math.max(top, cut.top),
    end = Math.min(bottom, cut.bottom);
  const result: Range[] = [];
  if (top < start) result.push(new Range(top, left, start - 1, right));
  if (left < cut.left) result.push(new Range(start, left, end, cut.left - 1));
  if (right > cut.right) result.push(new Range(start, cut.right + 1, end, right));
  if (bottom > end) result.push(new Range(end + 1, left, bottom, right));
  return result;
}

// The input rectangles are disjoint and sorted by top row. Adjacent
// columns between any two vertical edges have identical occupied rows.
function* verticalRuns(ordered: readonly Range[], column: number) {
  let top = 0,
    bottom = 0;
  for (const area of ordered) {
    if (column < area.left || column > area.right) continue;
    if (area.top !== bottom + 1 || !top) {
      if (top) yield { top, bottom };
      top = area.top;
    }
    bottom = area.bottom;
  }
  if (top) yield { top, bottom };
}

// ExcelJS takes the first remaining cell in row order, grows downward,
// then takes adjacent columns covering that entire height. Hold just
// one run per strip so storage depends on edges, even for full sheets.
export function* namedRectangles(ranges: readonly Range[]): Iterable<Range> {
  if (ranges.length < 2) {
    yield* ranges;
    return;
  }
  const ordered = [...ranges].sort((a, b) => a.top - b.top);
  const cuts = [...new Set(ranges.flatMap((r) => [r.left, r.right + 1]))].sort((a, b) => a - b);
  const strips = cuts.slice(0, -1).map((left, i) => {
    const runs = verticalRuns(ordered, left);
    return { left, right: cuts[i + 1]! - 1, runs, current: runs.next().value };
  });
  for (;;) {
    let first = -1,
      top = Infinity;
    for (const [i, strip] of strips.entries()) {
      if (strip.current && strip.current.top < top) {
        top = strip.current.top;
        first = i;
      }
    }
    if (first < 0) return;
    const start = strips[first]!;
    const bottom = start.current!.bottom;
    let right = start.right;
    for (let i = first; i < strips.length; i++) {
      const strip = strips[i]!;
      const run = strip.current;
      if (!run || run.top !== top || run.bottom < bottom) break;
      right = strip.right;
      if (run.bottom === bottom) strip.current = strip.runs.next().value;
      else run.top = bottom + 1;
    }
    yield new Range(top, start.left, bottom, right);
  }
}
