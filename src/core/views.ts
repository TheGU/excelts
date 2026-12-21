import { columnLabel, parseAddress } from './address.js';

export interface WorksheetViewCommon {
  readonly workbookViewId?: number;
  readonly rightToLeft?: boolean;
  readonly activeCell?: string;
  readonly showRuler?: boolean;
  readonly showRowColHeaders?: boolean;
  readonly showGridLines?: boolean;
  readonly zoomScale?: number;
  readonly zoomScaleNormal?: number;
}
type Presentation = 'pageBreakPreview' | 'pageLayout';
export interface WorksheetViewNormal {
  readonly state?: 'normal';
  readonly style?: Presentation;
}
interface Panes {
  readonly xSplit?: number;
  readonly ySplit?: number;
  readonly topLeftCell?: string;
}
export interface WorksheetViewFrozen extends Panes {
  readonly state: 'frozen';
  readonly style?: 'pageBreakPreview';
}
export interface WorksheetViewSplit extends Panes {
  readonly state: 'split';
  readonly style?: Presentation;
  readonly activePane?: 'topLeft' | 'topRight' | 'bottomLeft' | 'bottomRight';
}
export type WorksheetView = WorksheetViewCommon &
  (WorksheetViewNormal | WorksheetViewFrozen | WorksheetViewSplit);
export type FrozenView = WorksheetViewCommon & WorksheetViewFrozen;

function canonical(address: string): string {
  const { row, col } = parseAddress(address);
  return columnLabel(col) + row;
}

function normalize(input: WorksheetView): WorksheetView {
  const common = { ...input };
  const id = input.workbookViewId;
  if (id !== undefined && (!Number.isInteger(id) || id < 0 || id > 4294967295))
    throw new RangeError('Invalid workbook view index');
  if (input.activeCell !== undefined) common.activeCell = canonical(input.activeCell);
  if (input.style !== undefined && !['pageBreakPreview', 'pageLayout'].includes(input.style))
    throw new RangeError('Invalid sheet presentation');
  for (const key of ['rightToLeft', 'showRuler', 'showRowColHeaders', 'showGridLines'] as const) {
    if (input[key] !== undefined && typeof input[key] !== 'boolean')
      throw new TypeError('Invalid sheet display flag');
  }
  for (const zoom of [input.zoomScale, input.zoomScaleNormal]) {
    if (zoom !== undefined && (!Number.isInteger(zoom) || zoom < 10 || zoom > 400))
      throw new RangeError('Zoom must be from 10 to 400 percent');
  }
  if (input.state === undefined || input.state === 'normal') return { ...common, state: 'normal' };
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
      ...common,
      state: 'split',
      xSplit,
      ySplit,
      ...(input.topLeftCell !== undefined && { topLeftCell: canonical(input.topLeftCell) }),
    };
  }
  if (!Number.isInteger(xSplit) || !Number.isInteger(ySplit) || common.style === 'pageLayout')
    throw new RangeError('Invalid frozen pane');
  const topLeftCell = canonical(input.topLeftCell ?? columnLabel(xSplit + 1) + (ySplit + 1));
  const { row, col } = parseAddress(topLeftCell);
  if (col <= xSplit || row <= ySplit)
    throw new RangeError('Top-left cell must be outside the frozen region');
  return { ...common, state: 'frozen', xSplit, ySplit, topLeftCell } as FrozenView;
}
export function normalizeViews(views: readonly WorksheetView[]): readonly WorksheetView[] {
  if (!Array.isArray(views)) throw new TypeError('Expected worksheet views');
  return Object.freeze(Array.from(views, (view) => Object.freeze(normalize(view))));
}
