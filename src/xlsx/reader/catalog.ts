import { loadedSheetName } from '../../core/sheet-name.js';
import type { WorksheetState } from '../../core/worksheet.js';
import { decodeText } from '../xml.js';
import { type Budget, invalid } from './budget.js';
import { child, children, type XmlNode } from './node.js';
import type { Package, Relationships } from './package.js';
import { relsPath } from './paths.js';
import { index } from './sheet.js';
export type Tab = { name: string; id: number; state: WorksheetState; path: string; number: string };

export function uses1904(book: XmlNode) {
  const flag = child(book, 'workbookPr')?.attrs.date1904;
  return flag === '1' || flag === 'true';
}
export function styleSheet(pkg: Package, path: string, budget: Budget) {
  return pkg.read(path, 'styleSheet', (node, parent) => {
    if (
      (node.name === 'xf' && (parent.name === 'cellXfs' || parent.name === 'cellStyleXfs')) ||
      (node.name === 'dxf' && parent.name === 'dxfs') ||
      (node.name === 'cellStyle' && parent.name === 'cellStyles') ||
      (node.name === 'rgbColor' && parent.name === 'indexedColors')
    )
      budget.take('maxStyles');
    return false;
  });
}
export function catalog(book: XmlNode, rels: Relationships, budget: Budget) {
  // Names refer to tab positions, which include the sheets this reader skips.
  const positions: (Tab | undefined)[] = [];
  const tabs = new Map<string, Tab>(),
    relationships = new Map<string, Tab>();
  const names = new Set<string>(),
    ids = new Set<number>();
  let hidden = false;
  for (const node of children(child(book, 'sheets') ?? invalid('PACKAGE'), 'sheet')) {
    budget.take('maxWorksheets');
    const rel = rels.get(node.attrs['r:id'] ?? invalid('PACKAGE')) ?? invalid('PACKAGE');
    // Chart, dialog and macro sheets have no cells. ExcelJS skips them too.
    if (rel.kind !== 'worksheet') {
      hidden ||= /^xl\/worksheets\/sheet\d+\.xml$/.test(rel.target);
      positions.push(undefined);
      continue;
    }
    const id = index(node.attrs.sheetId);
    const name = decodeText(node.attrs.name ?? invalid());
    try {
      loadedSheetName(name);
    } catch {
      invalid();
    }
    if (!id || id > 0xffffffff || ids.has(id) || names.has(name.toLowerCase())) invalid();
    names.add(name.toLowerCase());
    ids.add(id);
    const path = rel.target,
      number = /sheet(\d+)\.xml$/.exec(path)?.[1] ?? String(id);
    if (tabs.has(path)) invalid('PACKAGE');
    const tab = { name, id, state: sheetState(node.attrs.state), path, number };
    positions.push(tab);
    tabs.set(path, tab);
    relationships.set(relsPath(path), tab);
  }
  // ExcelJS reads a worksheet part through any relationship type. Losing all of
  // them to an unknown type would pass off the workbook as one without cells.
  if (!positions.length || (hidden && !tabs.size)) invalid('PACKAGE');
  return { positions, tabs, relationships };
}

// Producers also write states such as "show" that have no meaning in the schema.
export function sheetState(state: string | undefined): WorksheetState {
  return state === 'hidden' || state === 'veryHidden' ? state : 'visible';
}
