import { looseFlag } from '../core/loose.js';
import { optional } from './reader/budget.js';
import { child, children, type XmlNode } from './reader/node.js';

export interface WorkbookView {
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  firstSheet?: number;
  activeTab?: number;
  /** Model capture and XLSX output accept visible, hidden and veryHidden. */
  visibility?: string;
}
export interface CalculationProperties {
  fullCalcOnLoad: boolean;
}

const coordinates = [
  ['x', 'xWindow'],
  ['y', 'yWindow'],
  ['width', 'windowWidth'],
  ['height', 'windowHeight'],
  ['firstSheet', 'firstSheet'],
  ['activeTab', 'activeTab'],
] as const;

// Read live properties once, including inherited getters. Only checked fields
// belong in the transferred model or serialized window.
export function captureWorkbookView(view: WorkbookView): WorkbookView {
  const captured: WorkbookView = {};
  for (const [key] of coordinates) {
    const n = view[key];
    if (n === undefined) continue;
    const signed = key === 'x' || key === 'y';
    if (
      !Number.isInteger(n) ||
      n < (signed ? -2147483648 : 0) ||
      n > (signed ? 2147483647 : 4294967295)
    )
      throw new RangeError('Invalid workbook window setting');
    captured[key] = n;
  }
  const visibility = view.visibility;
  if (visibility !== undefined) {
    if (!['visible', 'hidden', 'veryHidden'].includes(visibility))
      throw new RangeError('Invalid workbook visibility');
    captured.visibility = visibility;
  }
  return captured;
}

export function bookViewsXml(views: readonly WorkbookView[]): string {
  // ExcelJS writes no window list for null or undefined.
  const body = (views ?? []).map((input) => {
    const view = captureWorkbookView(input);
    // ExcelJS uses different window dimensions on write and on import.
    const normalized = {
      ...view,
      x: view.x ?? 0,
      y: view.y ?? 0,
      width: view.width || 12000,
      height: view.height || 24000,
    };
    const attrs = coordinates
      .map(([key, attr]) => (normalized[key] === undefined ? '' : ` ${attr}="${normalized[key]}"`))
      .join('');
    const visibility =
      view.visibility && view.visibility !== 'visible' ? ` visibility="${view.visibility}"` : '';
    return `<workbookView${attrs}${visibility}/>`;
  });
  return body.length ? '<bookViews>' + body.join('') + '</bookViews>' : '';
}

export function calcXml(calc: CalculationProperties): string {
  // ExcelJS only asks for a calculation when the flag is true.
  const flag = looseFlag(calc.fullCalcOnLoad) ?? false;
  if (typeof flag !== 'boolean') throw new TypeError('Invalid calculation setting');
  return `<calcPr fullCalcOnLoad="${flag ? '1' : '0'}"/>`;
}

export function readBookViews(workbook: XmlNode): WorkbookView[] {
  const container = child(workbook, 'bookViews');
  if (!container) return [];
  return children(container, 'workbookView').map(({ attrs }) => {
    const view: WorkbookView = { x: 0, y: 0, width: 25000, height: 10000, visibility: 'visible' };
    for (const [key, attr] of coordinates) {
      const value = attrs[attr];
      if (value === undefined) continue;
      optional(() => Object.assign(view, captureWorkbookView({ [key]: Number(value) })));
    }
    const { visibility } = attrs;
    if (visibility !== undefined)
      optional(() => Object.assign(view, captureWorkbookView({ visibility })));
    return view;
  });
}
export function readCalc(workbook: XmlNode): CalculationProperties {
  const value = child(workbook, 'calcPr')?.attrs.fullCalcOnLoad;
  return { fullCalcOnLoad: value !== '0' && value !== 'false' };
}
