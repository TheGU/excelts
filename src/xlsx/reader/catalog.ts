import { checkedSheetName } from '../../core/sheet-name.js';
import type { WorksheetState } from '../../core/worksheet.js';
import { spreadsheet, decodeText } from '../xml.js';
import { type Budget, invalid } from './budget.js';
import { child, children, type XmlNode } from './node.js';
import type { Package, Relationships } from './package.js';
import { relsPath } from './paths.js';
import { index } from './sheet.js';
export type Tab = { name: string; id: number; state: WorksheetState; path: string; number: string };

export function uses1904(book: XmlNode) {
  const flag = child(book, 'workbookPr')?.attrs.date1904 ?? '0';
  if (!['1', '0', 'true', 'false'].includes(flag)) invalid();
  return flag === '1' || flag === 'true';
}
export function styleSheet(pkg: Package, path: string, budget: Budget) {
  return pkg.read(path, 'styleSheet', (node, parent) => {
    if (
      (node.name === 'xf' && parent.name === 'cellXfs') ||
      (node.name === 'dxf' && parent.name === 'dxfs')
    )
      budget.take('maxStyles');
    return false;
  });
}
export function catalog(pkg: Package, book: XmlNode, rels: Relationships, budget: Budget) {
  const tabs = new Map<string, Tab>(),
    relationships = new Map<string, Tab>();
  const names = new Set<string>(),
    ids = new Set<number>();
  const sheets = children(book, 'sheets');
  if (sheets.length !== 1) invalid('PACKAGE');
  for (const node of sheets[0]!.children) {
    budget.take('maxWorksheets');
    if (node.name !== 'sheet' || node.uri !== spreadsheet) invalid('PACKAGE');
    const id = index(node.attrs.sheetId);
    const name = decodeText(node.attrs.name ?? invalid());
    try {
      checkedSheetName(name);
    } catch {
      invalid();
    }
    const state = node.attrs.state ?? 'visible';
    if (!id || id > 0xffffffff || ids.has(id) || names.has(name.toLowerCase())) invalid();
    if (state !== 'visible' && state !== 'hidden' && state !== 'veryHidden') invalid();
    names.add(name.toLowerCase());
    ids.add(id);
    const rel = rels.get(node.attrs['r:id'] ?? invalid('PACKAGE'));
    if (!rel || rel.kind !== 'worksheet' || tabs.has(rel.target)) invalid('PACKAGE');
    const path = rel.target,
      number = /sheet(\d+)\.xml$/.exec(path)?.[1] ?? String(id);
    pkg.checkType(path, 'worksheet');
    const tab = { name, id, state, path, number } satisfies Tab;
    tabs.set(path, tab);
    relationships.set(relsPath(path), tab);
  }
  if (!tabs.size) invalid('PACKAGE');
  return { tabs, relationships };
}
