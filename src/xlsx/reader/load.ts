import { conditionalReader } from '../conditional-formatting.js';
import { readDifferentials } from '../differential.js';
import { DefinedNames } from '../../core/defined-names.js';
import { readNames } from '../names.js';
import type { WorkbookBase } from '../../workbook.js';
import { readMetadata } from '../metadata.js';
import { readBookViews, readCalc } from '../workbook-views.js';
import { Worksheet } from '../../core/worksheet.js';
import { checkText } from '../../core/value.js';
import { spreadsheet } from '../xml.js';
import { openArchive } from './archive.js';
import { type Budget, invalid, XlsxReadError } from './budget.js';
import { children } from './node.js';
import { catalog, styleSheet, uses1904 } from './catalog.js';
import { Package, single } from './package.js';
import { readSheet } from './sheet.js';
import { documentStyles } from './styles.js';
import { type SharedString, readString } from './values.js';

function readModel<Owner extends WorkbookBase>(pkg: Package, budget: Budget, owner: Owner) {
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
  const date1904 = uses1904(book);
  const rels = pkg.relationships(path, ['styles', 'sharedStrings', 'worksheet', 'theme']);
  const themePath = single(rels, 'theme');
  const details = themePath ? { themes: { theme1: pkg.theme(themePath) } } : {};
  const stylePath = single(rels, 'styles');
  const styleRoot = stylePath ? styleSheet(pkg, stylePath, budget) : undefined;
  // One lazy view per style index in this document. Independent loads
  // and the streaming reader's immutable cache never share these handles.
  const styles = styleRoot ? documentStyles(styleRoot) : [];
  const differentials = styleRoot ? readDifferentials(styleRoot) : [];
  const readConditionals = conditionalReader(differentials);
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
  const sheets = new Map<number, Worksheet<Owner>>();
  const tableNames = new Set<string>(),
    tableIds = new Set<number>();
  const { tabs } = catalog(pkg, book, rels, budget);
  for (const { id, name, state, path } of tabs.values()) {
    const sheet = new Worksheet(owner, id, name);
    sheet.orderNo = sheets.size;
    sheet.state = state;
    readSheet(pkg, path, sheet, {
      budget,
      date1904,
      styles,
      readConditionals,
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
  if (defined[0]) readNames(defined[0], sheets, definedNames, budget);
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

export async function readXlsx<Owner extends WorkbookBase>(
  input: Uint8Array,
  budget: Budget,
  owner: Owner,
) {
  try {
    const parts = await openArchive(input, budget);
    return readModel(new Package(parts, budget), budget, owner);
  } catch (error) {
    if (error instanceof XlsxReadError) throw error;
    invalid();
  }
}
