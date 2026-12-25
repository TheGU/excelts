import {
  excelJsDefaultBreakMax,
  pageSetup,
  rowBreak,
  type PageSetup,
  type RowBreak,
} from '../core/page-setup.js';
import { child, children, type XmlNode } from './reader/node.js';
import { invalid } from './reader/budget.js';
import { escapeAttribute } from './xml.js';

const margins = ['left', 'right', 'top', 'bottom', 'header', 'footer'] as const;
const numbers = [
  'paperSize',
  'horizontalDpi',
  'verticalDpi',
  'scale',
  'fitToWidth',
  'fitToHeight',
  'firstPageNumber',
  'copies',
] as const;
const flags = ['blackAndWhite', 'draft', 'usePrinterDefaults'] as const;
const options = [
  ['horizontalCentered', 'horizontalCentered'],
  ['verticalCentered', 'verticalCentered'],
  ['showGridLines', 'gridLines'],
  ['showRowColHeaders', 'headings'],
] as const;

function flag(s: string): boolean {
  if (s === 'true' || s === '1') return true;
  if (s === 'false' || s === '0') return false;
  return invalid();
}
function attr(name: string, value: number | string | undefined): string {
  return value === undefined ? '' : ` ${name}="${escapeAttribute(String(value))}"`;
}

export function pageXml(page: PageSetup): string {
  const print = options.map(([key, name]) => (page[key] ? attr(name, 1) : '')).join('');
  const margin = margins.map((key) => attr(key, page.margins[key])).join('');
  const attrs =
    numbers.map((key) => attr(key, page[key])).join('') +
    flags.map((key) => (page[key] ? attr(key, 1) : '')).join('') +
    attr('orientation', page.orientation) +
    attr('pageOrder', page.pageOrder) +
    attr('cellComments', page.cellComments === 'None' ? 'none' : page.cellComments) +
    attr('errors', page.errors) +
    (page.firstPageNumber === undefined ? '' : attr('useFirstPageNumber', 1));
  return (print ? `<printOptions${print}/>` : '') + `<pageMargins${margin}/><pageSetup${attrs}/>`;
}

export function readPage(root: XmlNode): Partial<PageSetup> {
  const page = pageSetup();
  const setup = child(root, 'pageSetup')?.attrs;
  const props = child(root, 'sheetPr');
  const fit = props && child(props, 'pageSetUpPr')?.attrs.fitToPage;
  if (fit !== undefined) page.fitToPage = flag(fit);
  const margin = child(root, 'pageMargins')?.attrs;
  if (margin)
    for (const key of margins)
      if (margin[key] !== undefined) page.margins[key] = Number(margin[key]);
  const print = child(root, 'printOptions')?.attrs;
  if (print)
    for (const [key, name] of options) if (print[name] !== undefined) page[key] = flag(print[name]);
  if (setup) {
    for (const key of numbers) if (setup[key] !== undefined) page[key] = Number(setup[key]);
    for (const key of flags) if (setup[key] !== undefined) page[key] = flag(setup[key]);
    if (setup.useFirstPageNumber !== undefined)
      page.useFirstPageNumber = flag(setup.useFirstPageNumber);
    if (setup.orientation && setup.orientation !== 'default')
      page.orientation = setup.orientation as PageSetup['orientation'];
    if (setup.pageOrder) page.pageOrder = setup.pageOrder as PageSetup['pageOrder'];
    if (setup.errors) page.errors = setup.errors as PageSetup['errors'];
    if (setup.cellComments && setup.cellComments !== 'none')
      page.cellComments = setup.cellComments as PageSetup['cellComments'];
  }
  const result: Partial<PageSetup> = pageSetup(page);
  // Like ExcelJS, a sheet without printOptions reloads without these four flags.
  if (!print) for (const [key] of options) delete result[key];
  return result;
}

export function breaksXml(breaks: readonly RowBreak[]): string {
  if (!breaks.length) return '';
  let manual = 0;
  const entries = breaks.map((entry) => {
    const { id, min, max, man } = rowBreak(entry.id, entry.min, entry.max, entry.man);
    manual += man;
    return `<brk id="${id}" min="${min}" max="${max}" man="${man}"/>`;
  });
  return `<rowBreaks count="${entries.length}" manualBreakCount="${manual}">${entries.join('')}</rowBreaks>`;
}
export function readBreaks(node: XmlNode): RowBreak[] {
  return children(node, 'brk').map(({ attrs }) => {
    const max =
      attrs.max === undefined || attrs.max === String(excelJsDefaultBreakMax)
        ? undefined
        : Number(attrs.max);
    return rowBreak(Number(attrs.id), Number(attrs.min ?? 0), max, Number(flag(attrs.man ?? '0')));
  });
}
