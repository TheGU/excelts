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
