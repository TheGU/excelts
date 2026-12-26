import {
  excelJsDefaultBreakMax,
  pageSetup,
  type exportedPageSetup,
  rowBreak,
  type PageSetup,
  type RowBreak,
} from '../core/page-setup.js';
import { child, children, type XmlNode } from './reader/node.js';
import { optional } from './reader/budget.js';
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

function flag(s: string | undefined): boolean {
  return s === 'true' || s === '1';
}
function attr(name: string, value: number | string | undefined): string {
  return value === undefined ? '' : ` ${name}="${escapeAttribute(String(value))}"`;
}

export function pageXml({ page, needsElement }: ReturnType<typeof exportedPageSetup>): string {
  const print = options.map(([key, name]) => (page[key] ? attr(name, 1) : '')).join('');
  const margin = margins.map((key) => attr(key, page.margins[key])).join('');
  const before = (print ? `<printOptions${print}/>` : '') + `<pageMargins${margin}/>`;
  if (!needsElement) return before;
  const attrs =
    numbers.map((key) => attr(key, page[key])).join('') +
    flags.map((key) => (page[key] ? attr(key, 1) : '')).join('') +
    attr('orientation', page.orientation) +
    attr('pageOrder', page.pageOrder) +
    attr('cellComments', page.cellComments === 'None' ? 'none' : page.cellComments) +
    attr('errors', page.errors) +
    // Zero with a false flag means automatic numbering.
    (page.firstPageNumber === undefined
      ? ''
      : attr('useFirstPageNumber', page.useFirstPageNumber === false ? 0 : 1));
  return `${before}<pageSetup${attrs}/>`;
}

export function readPage(root: XmlNode): Partial<PageSetup> {
  const page = pageSetup();
  // One unsupported setting must not affect the others.
  const assign = (setting: Partial<PageSetup>) =>
    optional(() => {
      // Keep the checked values, which leave out an unwritten token.
      const checked: Record<string, unknown> = { ...pageSetup(setting) };
      for (const key of Object.keys(setting))
        if (checked[key] !== undefined) Object.assign(page, { [key]: checked[key] });
    });
  const props = child(root, 'sheetPr');
  const fit = props && child(props, 'pageSetUpPr')?.attrs.fitToPage;
  page.fitToPage = flag(fit);
  const margin = child(root, 'pageMargins')?.attrs;
  if (margin)
    for (const key of margins)
      if (margin[key] !== undefined)
        assign({ margins: { ...page.margins, [key]: Number(margin[key]) } });
  const print = child(root, 'printOptions')?.attrs;
  if (print) for (const [key, name] of options) page[key] = flag(print[name]);
  const setup = child(root, 'pageSetup')?.attrs;
  if (setup) {
    for (const key of numbers) if (setup[key] !== undefined) assign({ [key]: Number(setup[key]) });
    for (const key of flags) if (setup[key] !== undefined) page[key] = flag(setup[key]);
    // Without its flag, the number has no effect.
    if (setup.useFirstPageNumber !== undefined || page.firstPageNumber !== undefined)
      page.useFirstPageNumber = flag(setup.useFirstPageNumber);
    for (const key of ['orientation', 'pageOrder', 'errors', 'cellComments'] as const)
      if (setup[key]) assign({ [key]: setup[key] });
  }
  // Like ExcelJS, a sheet without printOptions or pageSetup reloads without their settings.
  const result: Partial<PageSetup> = setup
    ? page
    : { fitToPage: page.fitToPage, margins: page.margins };
  for (const [key] of options)
    if (print) result[key] = page[key];
    else delete result[key];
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
  return children(node, 'brk').flatMap(({ attrs }) => {
    const max =
      attrs.max === undefined || attrs.max === String(excelJsDefaultBreakMax)
        ? undefined
        : Number(attrs.max);
    return (
      optional(() =>
        rowBreak(Number(attrs.id), Number(attrs.min ?? 0), max, Number(flag(attrs.man))),
      ) ?? []
    );
  });
}
