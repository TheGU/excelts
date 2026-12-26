import { parseAddress } from '../core/address.js';
import {
  normalizeViews,
  viewFlags,
  type WorksheetView,
  type WorksheetViewCommon,
  type WorksheetViewSplit,
} from '../core/views.js';
import { child, children, type XmlNode } from './reader/node.js';
import { optional } from './reader/budget.js';
import { escapeAttribute } from './xml.js';

const zooms = ['zoomScale', 'zoomScaleNormal'] as const;

function attr(key: string, value: string | number | undefined): string {
  return value === undefined ? '' : ` ${key}="${escapeAttribute(String(value))}"`;
}

function viewXml(view: WorksheetView, grid?: boolean): string {
  // Like ExcelJS, a view without an index belongs to the first window.
  let attrs = attr('workbookViewId', view.workbookViewId ?? 0);
  for (const key of viewFlags) {
    const flag = view[key] ?? (key === 'showGridLines' ? grid : undefined);
    if (flag !== undefined) attrs += attr(key, flag ? 1 : 0);
  }
  for (const key of zooms) attrs += attr(key, view[key]);
  attrs += attr('view', view.style);
  let pane = '',
    active: string | undefined;
  if (view.state === 'frozen' || view.state === 'split') {
    const { xSplit, ySplit, topLeftCell } = view;
    active =
      view.state === 'frozen'
        ? xSplit
          ? ySplit
            ? 'bottomRight'
            : 'topRight'
          : 'bottomLeft'
        : view.activePane === 'topLeft'
          ? undefined
          : view.activePane;
    pane =
      '<pane' +
      attr('xSplit', xSplit || undefined) +
      attr('ySplit', ySplit || undefined) +
      attr('topLeftCell', topLeftCell) +
      attr('activePane', active) +
      attr('state', view.state === 'frozen' ? 'frozen' : undefined) +
      '/>';
  }
  const selection =
    view.state === 'split' || active || view.activeCell
      ? '<selection' +
        attr('pane', active) +
        attr('activeCell', view.activeCell) +
        attr('sqref', view.activeCell) +
        '/>'
      : '';
  return `<sheetView${attrs}>${pane}${selection}</sheetView>`;
}
export function sheetViewsXml(views: readonly WorksheetView[], grid?: boolean): string {
  if (!views.length && grid === undefined) return '';
  return (
    '<sheetViews>' +
    (views.length ? views : [{}]).map((view) => viewXml(view, grid)).join('') +
    '</sheetViews>'
  );
}

// A file keeps the stricter reading: a view that export would have to
// change has damaged panes.
function checkedView(view: WorksheetView): WorksheetView {
  const normal = normalizeViews([view])[0]!;
  const corner = (input: WorksheetView) =>
    'topLeftCell' in input && input.topLeftCell ? parseAddress(input.topLeftCell) : undefined;
  const stated = view.state === 'frozen' ? corner(view) : undefined;
  const moved = corner(normal);
  if (
    normal.state !== (view.state ?? 'normal') ||
    (stated && (stated.row !== moved!.row || stated.col !== moved!.col))
  )
    throw new RangeError('Invalid worksheet view');
  return view;
}

function parseView(node: XmlNode): WorksheetView {
  const { attrs } = node;
  const common: WorksheetViewCommon = {
    workbookViewId: Number(attrs.workbookViewId ?? 0),
    rightToLeft: false,
    showRuler: true,
    showRowColHeaders: true,
    showGridLines: true,
    zoomScale: 100,
    zoomScaleNormal: 100,
  };
  for (const key of viewFlags) {
    const value = attrs[key];
    if (value !== undefined) common[key] = value === '1' || value === 'true';
  }
  for (const key of zooms) {
    const zoom = Math.trunc(Number(attrs[key]));
    // Excel writes zero for a zoom that follows the default. It allows 10 to 400.
    if (zoom) common[key] = Math.min(Math.max(zoom, 10), 400);
  }
  const style = attrs.view;
  const presentation = style === 'pageLayout' || style === 'pageBreakPreview' ? { style } : {};
  const pane = child(node, 'pane')?.attrs;
  const activePane = pane?.activePane ?? 'topLeft';
  const selection = children(node, 'selection').findLast(
    (item) => (item.attrs.pane ?? 'topLeft') === activePane,
  );
  if (selection?.attrs.activeCell) common.activeCell = selection.attrs.activeCell;
  if (!pane) return { ...common, ...presentation, state: 'normal' } as WorksheetView;
  const state = pane.state === 'frozenSplit' ? 'frozen' : (pane.state ?? 'split');
  const position = {
    xSplit: Number(pane.xSplit ?? 0),
    ySplit: Number(pane.ySplit ?? 0),
  };
  if (state === 'split') {
    const split = {
      ...common,
      ...presentation,
      ...position,
      // ExcelJS exposes this key even for a split with no scroll origin.
      topLeftCell: pane.topLeftCell || undefined,
      state,
      activePane,
    };
    return split as WorksheetViewSplit;
  }
  return {
    ...common,
    ...presentation,
    ...position,
    ...(pane.topLeftCell && { topLeftCell: pane.topLeftCell }),
    state,
  } as WorksheetView;
}
export function readSheetViews(container: XmlNode): WorksheetView[] {
  return children(container, 'sheetView').flatMap(
    (node) =>
      optional(() => checkedView(parseView(node))) ??
      // Without its panes the view still has flags such as the tab selection.
      optional(() => checkedView(parseView({ ...node, children: [] }))) ??
      [],
  );
}
