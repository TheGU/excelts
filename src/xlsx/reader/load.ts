import { loadedSheetNames } from '../../core/sheet-name.js';
import { conditionalReader } from '../conditional-formatting.js';
import { readDifferentials } from '../differential.js';
import { DefinedNames } from '../../core/defined-names.js';
import { readNames } from '../names.js';
import { markLoaded } from '../../core/loaded-pictures.js';
import type { WorkbookBase } from '../../workbook.js';
import type { ModelDetails } from '../../workbook-model.js';
import { isExcel2007 } from '../excel-2007.js';
import { readMetadata } from '../metadata.js';
import { readBookViews, readCalc, type WorkbookView } from '../workbook-views.js';
import { Worksheet } from '../../core/worksheet.js';
import { checkText } from '../../core/value.js';
import { spreadsheet } from '../xml.js';
import { readWorkbookProtection } from '../protection.js';
import { openArchive } from './archive.js';
import { type Budget, invalid, XlsxReadError } from './budget.js';
import { child } from './node.js';
import { catalog, styleSheet, uses1904, type Tab } from './catalog.js';
import { KeptParts } from './kept-parts.js';
import { first, Package } from './package.js';
import { readSheet } from './sheet.js';
import { documentStyles } from './styles.js';
import { type SharedString, readString } from './values.js';

// Window indexes count every tab. Point them at the same sheet after skipped
// tabs, since Excel may have to repair a workbook with an index past the end.
function remainingTabs(views: WorkbookView[], tabs: readonly (Tab | undefined)[]): WorkbookView[] {
  const kept = tabs.flatMap((tab, position) => (tab ? [{ tab, position }] : []));
  if (!kept.length || kept.length === tabs.length) return views;
  const visible = kept.filter(({ tab }) => tab.state === 'visible');
  const fallback = visible.length ? visible : kept;
  const indexes = tabs.map((tab, position) => {
    const candidates = tab ? kept : fallback;
    const distance = (other: (typeof kept)[number]) => Math.abs(other.position - position);
    const nearest = candidates.reduce((a, b) => (distance(b) < distance(a) ? b : a));
    return kept.indexOf(nearest);
  });
  for (const view of views)
    for (const key of ['activeTab', 'firstSheet'] as const) {
      const value = view[key];
      if (value !== undefined) view[key] = indexes[Math.min(value, indexes.length - 1)]!;
    }
  return views;
}

function readModel<Owner extends WorkbookBase>(pkg: Package, budget: Budget, owner: Owner) {
  const path = pkg.workbook;
  const properties = pkg.propertyPart('extended-properties');
  const metadata = readMetadata(pkg.propertyPart('core-properties'), properties);
  const book = pkg.read(path, 'workbook');
  const date1904 = uses1904(book);
  const rels = pkg.relationships(path);
  const themePath = first(rels, 'theme');
  const theme1 = themePath === undefined ? undefined : pkg.theme(themePath);
  const stylePath = first(rels, 'styles');
  const styleRoot = stylePath ? styleSheet(pkg, stylePath, budget) : undefined;
  // One lazy view per style index in this document. Independent loads
  // and the streaming reader's immutable cache never share these handles.
  const {
    styles,
    custom,
    details: styleDetails,
  } = styleRoot ? documentStyles(styleRoot) : { styles: [], custom: new Map(), details: {} };
  const details: ModelDetails = {
    ...styleDetails,
    ...(theme1 !== undefined && { themes: { theme1 } }),
  };
  const differentials = styleRoot ? readDifferentials(styleRoot) : [];
  const readConditionals = conditionalReader(differentials);
  const strings: SharedString[] = [];
  const stringPath = first(rels, 'sharedStrings');
  if (stringPath)
    pkg.read(stringPath, 'sst', (node, parent) => {
      if (parent.name !== 'sst') return false;
      if (node.uri !== spreadsheet || node.name !== 'si') return true;
      budget.take('maxSharedStrings');
      const text = readString(node, true);
      if (typeof text === 'string') checkText(text);
      strings.push(text);
      return true;
    });
  const dynamicCells = pkg.dynamicCells();
  const { images, imageIds } = pkg.media();
  const keptParts = new KeptParts(pkg, budget, {
    imageIds,
    numberFormats: custom,
    differentials,
    excel2007: isExcel2007(properties, book),
  });
  const cellImages = pkg.cellImages(imageIds);
  for (const image of cellImages?.values() ?? []) markLoaded(image, owner);
  const sheets = new Map<number, Worksheet<Owner>>();
  const tableNames = new Set<string>();
  const { positions, tabs } = catalog(book, rels, budget);
  const found = [...tabs.values()];
  const names = loadedSheetNames(found.map(({ name }) => name));
  const renamed = new Map<string, string>();
  for (const [i, { id, name, state, path }] of found.entries()) {
    const sheet = new Worksheet(owner, id, names[i]!);
    if (sheet.name !== name) renamed.set(name, sheet.name);
    sheet.orderNo = sheets.size;
    sheet.state = state;
    readSheet(pkg, path, sheet, {
      budget,
      date1904,
      styles,
      readConditionals,
      differentials,
      dynamicCells,
      cellImages,
      strings,
      tableNames,
      imageIds,
      keptParts,
    });
    sheets.set(id, sheet);
  }
  const definedNames = new DefinedNames(sheets);
  const defined = child(book, 'definedNames');
  if (defined)
    readNames(
      defined,
      positions.map((tab) => tab && sheets.get(tab.id)),
      sheets,
      definedNames,
      budget,
      renamed,
    );
  const protection = child(book, 'workbookProtection');
  budget.checkpoint();
  return {
    workbookProtection: protection && readWorkbookProtection(protection),
    sheets,
    images,
    definedNames,
    date1904,
    metadata,
    details,
    views: remainingTabs(readBookViews(book), positions),
    calcProperties: readCalc(book),
  };
}

export async function readXlsx<Owner extends WorkbookBase>(
  input: Uint8Array,
  budget: Budget,
  owner: Owner,
) {
  try {
    let pkg: Package | undefined;
    await openArchive(input, budget, (parts) => {
      pkg = new Package(parts, budget);
      return pkg.needed();
    });
    return budget.run(() => readModel(pkg!, budget, owner));
  } catch (error) {
    if (error instanceof XlsxReadError) throw error;
    invalid();
  }
}
