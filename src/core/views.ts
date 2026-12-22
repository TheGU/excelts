import { columnLabel, parseAddress } from './address.js';

export const viewFlags = [
  'rightToLeft',
  'tabSelected',
  'showRuler',
  'showRowColHeaders',
  'showGridLines',
] as const;

export interface WorksheetViewCommon {
  workbookViewId?: number;
  rightToLeft?: boolean;
  tabSelected?: boolean;
  activeCell?: string;
  showRuler?: boolean;
  showRowColHeaders?: boolean;
  showGridLines?: boolean;
  zoomScale?: number;
  zoomScaleNormal?: number;
}
type Presentation = 'pageBreakPreview' | 'pageLayout';
export interface WorksheetViewNormal {
  state?: 'normal';
  style?: Presentation;
}
interface Panes {
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
}
export interface WorksheetViewFrozen extends Panes {
  state: 'frozen';
  style?: 'pageBreakPreview';
}
export interface WorksheetViewSplit extends Panes {
  state: 'split';
  style?: Presentation;
  activePane?: 'topLeft' | 'topRight' | 'bottomLeft' | 'bottomRight';
}
export type WorksheetView = WorksheetViewCommon &
  (WorksheetViewNormal | WorksheetViewFrozen | WorksheetViewSplit);
export type FrozenView = WorksheetViewCommon & WorksheetViewFrozen;

function canonical(address: string): string {
  const { row, col } = parseAddress(address);
  return columnLabel(col) + row;
}

function normalize(view: WorksheetView): WorksheetView {
  if (!view || typeof view !== 'object' || Array.isArray(view))
    throw new TypeError('Expected a worksheet view');
  // Take one reading of each field before validating caller-owned settings.
  const input = { ...view };
  const { workbookViewId: id, style } = input;
  if (id !== undefined && (!Number.isInteger(id) || id < 0 || id > 4294967295))
    throw new RangeError('Invalid workbook view index');
  if (input.activeCell !== undefined) input.activeCell = canonical(input.activeCell);
  if (style !== undefined && !['pageBreakPreview', 'pageLayout'].includes(style))
    throw new RangeError('Invalid sheet presentation');
  for (const key of viewFlags) {
    if (input[key] !== undefined && typeof input[key] !== 'boolean')
      throw new TypeError('Invalid sheet display flag');
  }
  for (const zoom of [input.zoomScale, input.zoomScaleNormal]) {
    if (zoom !== undefined && (!Number.isInteger(zoom) || zoom < 10 || zoom > 400))
      throw new RangeError('Zoom must be from 10 to 400 percent');
  }
  if (input.state === undefined || input.state === 'normal') return { ...input, state: 'normal' };
  if (input.state !== 'frozen' && input.state !== 'split')
    throw new RangeError('Invalid worksheet view');
  const { xSplit = 0, ySplit = 0 } = input;
  if (
    !Number.isFinite(xSplit) ||
    !Number.isFinite(ySplit) ||
    xSplit < 0 ||
    ySplit < 0 ||
    (!xSplit && !ySplit)
  )
    throw new RangeError('Invalid split position');
  if (input.state === 'split') {
    if (
      input.activePane !== undefined &&
      !['topLeft', 'topRight', 'bottomLeft', 'bottomRight'].includes(input.activePane)
    )
      throw new RangeError('Invalid active pane');
    return {
      ...input,
      state: 'split',
      xSplit,
      ySplit,
      ...(input.topLeftCell !== undefined && { topLeftCell: canonical(input.topLeftCell) }),
    };
  }
  if (!Number.isInteger(xSplit) || !Number.isInteger(ySplit) || style === 'pageLayout')
    throw new RangeError('Invalid frozen pane');
  const topLeftCell = canonical(input.topLeftCell ?? columnLabel(xSplit + 1) + (ySplit + 1));
  const { row, col } = parseAddress(topLeftCell);
  if (col <= xSplit || row <= ySplit)
    throw new RangeError('Top-left cell must be outside the frozen region');
  return { ...input, state: 'frozen', xSplit, ySplit, topLeftCell };
}
export function normalizeViews(views: readonly WorksheetView[]): readonly WorksheetView[] {
  if (!Array.isArray(views)) throw new TypeError('Expected worksheet views');
  return Object.freeze(Array.from(views, (view) => Object.freeze(normalize(view))));
}
