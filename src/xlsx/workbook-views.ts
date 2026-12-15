import { child, children, type XmlNode } from './reader/node.js';

export interface WorkbookView {
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  firstSheet?: number;
  activeTab?: number;
  visibility?: 'visible' | 'hidden' | 'veryHidden';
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

export function validateWorkbookView(view: WorkbookView): void {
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
  }
  if (
    view.visibility !== undefined &&
    !['visible', 'hidden', 'veryHidden'].includes(view.visibility)
  )
    throw new RangeError('Invalid workbook visibility');
}

export function bookViewsXml(views: readonly WorkbookView[]): string {
  const body = views.map((view) => {
    validateWorkbookView(view);
    const attrs = coordinates
      .map(([key, attr]) => (view[key] === undefined ? '' : ` ${attr}="${view[key]}"`))
      .join('');
    const visibility = view.visibility ? ` visibility="${view.visibility}"` : '';
    return `<workbookView${attrs}${visibility}/>`;
  });
  return '<bookViews>' + (body.join('') || '<workbookView/>') + '</bookViews>';
}

export function calcXml(calc: CalculationProperties): string {
  if (typeof calc.fullCalcOnLoad !== 'boolean') throw new TypeError('Invalid calculation setting');
  return `<calcPr fullCalcOnLoad="${calc.fullCalcOnLoad ? '1' : '0'}"/>`;
}

export function readBookViews(workbook: XmlNode): WorkbookView[] {
  const container = child(workbook, 'bookViews');
  if (!container) return [];
  return children(container, 'workbookView').map(({ attrs }) => {
    const view: WorkbookView = {};
    for (const [key, attr] of coordinates) {
      const value = attrs[attr];
      if (value === undefined) continue;
      if (!/^-?\d+$/.test(value)) throw new RangeError('Invalid workbook window setting');
      view[key] = Number(value);
    }
    if (attrs.visibility !== undefined)
      view.visibility = attrs.visibility as NonNullable<WorkbookView['visibility']>;
    validateWorkbookView(view);
    return view;
  });
}
export function readCalc(workbook: XmlNode): CalculationProperties {
  const value = child(workbook, 'calcPr')?.attrs.fullCalcOnLoad ?? '1';
  if (!['1', '0', 'true', 'false'].includes(value))
    throw new RangeError('Invalid calculation setting');
  return { fullCalcOnLoad: value === '1' || value === 'true' };
}
