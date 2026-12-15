import { Worksheet } from '../../core/worksheet.js';
import { checkText } from '../../core/value.js';
import { spreadsheet } from '../xml.js';
import { openArchive } from './archive.js';
import { type Budget, invalid, XlsxReadError } from './budget.js';
import { child, children } from './node.js';
import { Package, single } from './package.js';
import { index, readSheet } from './sheet.js';
import { readStyles } from './styles.js';
import { type SharedString, decodeText, readString } from './values.js';

function readModel(pkg: Package, budget: Budget) {
  const path =
    single(pkg.relationships('', ['officeDocument']), 'officeDocument') ?? invalid('PACKAGE');
  const book = pkg.read(path, 'workbook');
  for (const section of book.children) {
    if (
      section.uri === spreadsheet &&
      ['definedNames', 'workbookProtection'].includes(section.name) &&
      !section.children.length &&
      !Object.keys(section.attrs).length
    )
      continue;
    if (
      section.uri !== spreadsheet ||
      !['fileVersion', 'workbookPr', 'bookViews', 'sheets', 'calcPr'].includes(section.name)
    )
      invalid('UNSUPPORTED');
  }
  const flag = child(book, 'workbookPr')?.attrs.date1904 ?? '0';
  if (!['1', '0', 'true', 'false'].includes(flag)) invalid();
  const date1904 = flag === '1' || flag === 'true';
  const rels = pkg.relationships(path, ['styles', 'sharedStrings', 'worksheet']);
  const stylePath = single(rels, 'styles');
  const styles = stylePath
    ? readStyles(
        pkg.read(stylePath, 'styleSheet', (node, parent) => {
          if (node.name === 'xf' && parent?.name === 'cellXfs') budget.take('maxStyles');
          return false;
        }),
      )
    : [];
  const strings: SharedString[] = [];
  const stringPath = single(rels, 'sharedStrings');
  if (stringPath) {
    const sst = pkg.read(stringPath, 'sst', (node, parent) => {
      if (node.uri !== spreadsheet || node.name !== 'si' || parent?.name !== 'sst') return false;
      budget.take('maxSharedStrings');
      const text = readString(node);
      if (typeof text === 'string') checkText(text);
      strings.push(text);
      return true;
    });
    if (sst.children.length) invalid('UNSUPPORTED');
  }
  const names = new Set<string>();
  const sheets = new Map<number, Worksheet>();
  const tabs = children(book, 'sheets');
  if (tabs.length !== 1) invalid('PACKAGE');
  for (const node of tabs[0]!.children) {
    budget.take('maxWorksheets');
    if (node.name !== 'sheet' || node.uri !== spreadsheet) invalid('PACKAGE');
    const id = index(node.attrs.sheetId);
    const name = decodeText(node.attrs.name ?? invalid());
    if (!id || id > 0xffffffff || sheets.has(id) || names.has(name.toLowerCase())) invalid();
    if ((node.attrs.state ?? 'visible') !== 'visible') invalid('UNSUPPORTED');
    names.add(name.toLowerCase());
    const rel = rels.get(node.attrs['r:id'] ?? invalid('PACKAGE'));
    if (!rel || rel.kind !== 'worksheet') invalid('PACKAGE');
    const sheet = new Worksheet(id, name);
    readSheet(pkg, rel.target, sheet, { budget, date1904, styles, strings });
    sheets.set(id, sheet);
  }
  if (!sheets.size) invalid('PACKAGE');
  budget.checkpoint();
  return { sheets, date1904 };
}

export async function readXlsx(input: Uint8Array, budget: Budget) {
  try {
    const parts = await openArchive(input, budget);
    return readModel(new Package(parts, budget), budget);
  } catch (error) {
    if (error instanceof XlsxReadError) throw error;
    invalid();
  }
}
