import { readDifferentials } from '../differential.js';
import { DefinedNames } from '../../core/defined-names.js';
import { readNames } from '../names.js';
import type { Workbook } from '../../workbook.js';
import { readMetadata } from '../metadata.js';
import { readBookViews, readCalc } from '../workbook-views.js';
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

function readModel(pkg: Package, budget: Budget, owner: Workbook) {
  const rootRels = pkg.relationships('', [
    'officeDocument',
    'core-properties',
    'extended-properties',
  ]);
  const path = single(rootRels, 'officeDocument') ?? invalid('PACKAGE');
  const metadata = readMetadata(
    pkg.propertyPart(rootRels, 'core-properties'),
    pkg.propertyPart(rootRels, 'extended-properties'),
  );
  const book = pkg.read(path, 'workbook');
  for (const section of book.children) {
    if (
      section.uri === spreadsheet &&
      section.name === 'workbookProtection' &&
      !section.children.length &&
      !Object.keys(section.attrs).length
    )
      continue;
    if (
      section.uri !== spreadsheet ||
      !['fileVersion', 'workbookPr', 'bookViews', 'sheets', 'calcPr', 'definedNames'].includes(
        section.name,
      )
    )
      invalid('UNSUPPORTED');
  }
  const flag = child(book, 'workbookPr')?.attrs.date1904 ?? '0';
  if (!['1', '0', 'true', 'false'].includes(flag)) invalid();
  const date1904 = flag === '1' || flag === 'true';
  const rels = pkg.relationships(path, ['styles', 'sharedStrings', 'worksheet', 'theme']);
  const themePath = single(rels, 'theme');
  const details = themePath ? { themes: { theme1: pkg.theme(themePath) } } : {};
  const stylePath = single(rels, 'styles');
  const styleRoot = stylePath
    ? pkg.read(stylePath, 'styleSheet', (node, parent) => {
        if (
          (node.name === 'xf' && parent?.name === 'cellXfs') ||
          (node.name === 'dxf' && parent?.name === 'dxfs')
        )
          budget.take('maxStyles');
        return false;
      })
    : undefined;
  const styles = styleRoot ? readStyles(styleRoot) : [];
  const differentials = styleRoot ? readDifferentials(styleRoot) : [];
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
  const { images, imageIds } = pkg.media();
  const names = new Set<string>();
  const sheets = new Map<number, Worksheet>();
  const tableNames = new Set<string>(),
    tableIds = new Set<number>();
  const tabs = children(book, 'sheets');
  if (tabs.length !== 1) invalid('PACKAGE');
  for (const node of tabs[0]!.children) {
    budget.take('maxWorksheets');
    if (node.name !== 'sheet' || node.uri !== spreadsheet) invalid('PACKAGE');
    const id = index(node.attrs.sheetId);
    const name = decodeText(node.attrs.name ?? invalid());
    if (!id || id > 0xffffffff || sheets.has(id) || names.has(name.toLowerCase())) invalid();
    const state = node.attrs.state ?? 'visible';
    if (state !== 'visible' && state !== 'hidden' && state !== 'veryHidden') invalid();
    names.add(name.toLowerCase());
    const rel = rels.get(node.attrs['r:id'] ?? invalid('PACKAGE'));
    if (!rel || rel.kind !== 'worksheet') invalid('PACKAGE');
    const sheet = new Worksheet(owner, id, name);
    sheet.state = state;
    readSheet(pkg, rel.target, sheet, {
      budget,
      date1904,
      styles,
      differentials,
      strings,
      tableNames,
      tableIds,
      imageIds,
    });
    sheets.set(id, sheet);
  }
  const defined = children(book, 'definedNames');
  if (defined.length > 1) invalid('PACKAGE');
  const definedNames = new DefinedNames(sheets);
  if (defined[0]) readNames(defined[0], [...sheets.values()], definedNames, budget);
  if (!sheets.size) invalid('PACKAGE');
  budget.checkpoint();
  return {
    sheets,
    images,
    definedNames,
    date1904,
    metadata,
    details,
    views: readBookViews(book),
    calcProperties: readCalc(book),
  };
}

export async function readXlsx(input: Uint8Array, budget: Budget, owner: Workbook) {
  try {
    const parts = await openArchive(input, budget);
    return readModel(new Package(parts, budget), budget, owner);
  } catch (error) {
    if (error instanceof XlsxReadError) throw error;
    invalid();
  }
}
