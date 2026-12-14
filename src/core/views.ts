import { columnLabel, parseAddress } from './address.js';

export interface FrozenView {
  readonly state: 'frozen';
  readonly xSplit?: number;
  readonly ySplit?: number;
  readonly topLeftCell?: string;
}

export function normalizeViews(views: readonly FrozenView[]): readonly FrozenView[] {
  if (!Array.isArray(views) || views.length > 1) {
    throw new RangeError('Views must contain zero or one frozen view');
  }
  if (views.length === 0) return Object.freeze([]);
  const input = views[0]!;
  if (!input || input.state !== 'frozen') throw new RangeError('View state must be frozen');
  const xSplit = input.xSplit ?? 0;
  const ySplit = input.ySplit ?? 0;
  if (
    !Number.isInteger(xSplit) ||
    !Number.isInteger(ySplit) ||
    xSplit < 0 ||
    ySplit < 0 ||
    (xSplit === 0 && ySplit === 0)
  ) {
    throw new RangeError(
      'Frozen splits must be nonnegative integers and at least one must be positive',
    );
  }
  const topLeftCell = input.topLeftCell ?? `${columnLabel(xSplit + 1)}${ySplit + 1}`;
  const { row, col } = parseAddress(topLeftCell);
  if (col <= xSplit || row <= ySplit)
    throw new RangeError('Top-left cell must be outside the frozen region');
  return Object.freeze([
    Object.freeze({
      state: 'frozen' as const,
      xSplit,
      ySplit,
      topLeftCell: `${columnLabel(col)}${row}`,
    }),
  ]);
}
