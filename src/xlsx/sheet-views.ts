import {
  viewFlags,
  type WorksheetView,
  type WorksheetViewCommon,
  type WorksheetViewSplit,
} from '../core/views.js';
import { child, children, type XmlNode } from './reader/node.js';
import { invalid } from './reader/budget.js';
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

function parseView(node: XmlNode): WorksheetView {
  const { attrs } = node;
  const id = attrs.workbookViewId ?? '0';
  if (!/^\d+$/.test(id)) invalid();
  const common: WorksheetViewCommon = {
    workbookViewId: Number(id),
    rightToLeft: false,
    showRuler: true,
    showRowColHeaders: true,
    showGridLines: true,
    zoomScale: 100,
    zoomScaleNormal: 100,
  };
  for (const key of viewFlags) {
    const value = attrs[key];
    if (value === undefined) continue;
    if (!['0', '1', 'false', 'true'].includes(value)) invalid();
    common[key] = value === '1' || value === 'true';
  }
  for (const key of zooms) if (attrs[key] !== undefined) common[key] = Number(attrs[key]);
  const style = attrs.view;
  if (style && style !== 'normal' && style !== 'pageLayout' && style !== 'pageBreakPreview')
    invalid('UNSUPPORTED');
  const presentation = style === 'pageLayout' || style === 'pageBreakPreview' ? { style } : {};
  const pane = child(node, 'pane')?.attrs;
  const activePane = pane?.activePane ?? 'topLeft';
  const selection = children(node, 'selection').findLast(
    (item) => (item.attrs.pane ?? 'topLeft') === activePane,
  );
  if (selection?.attrs.activeCell) common.activeCell = selection.attrs.activeCell;
  if (!pane) return { ...common, ...presentation, state: 'normal' } as WorksheetView;
  const state = pane.state === 'frozenSplit' ? 'frozen' : (pane.state ?? 'split');
  if (state !== 'split' && state !== 'frozen') invalid('UNSUPPORTED');
  // Missing coordinates default to zero. Number() would also coerce blank attributes.
  if (pane.xSplit?.trim() === '' || pane.ySplit?.trim() === '') invalid();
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
  return children(container, 'sheetView').map(parseView);
}
