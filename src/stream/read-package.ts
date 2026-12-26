import { partBytes, partChunks } from '../xlsx/reader/archive.js';
import { type Budget, invalid } from '../xlsx/reader/budget.js';
import { catalog, styleSheet, type Tab } from '../xlsx/reader/catalog.js';
import { workbookPart, type Relationship } from '../xlsx/reader/parts.js';
import { first, Package } from '../xlsx/reader/package.js';
import { relsPath } from '../xlsx/reader/paths.js';
import { streamStyles } from '../xlsx/reader/styles.js';
import { readString, type SharedString } from '../xlsx/reader/values.js';
import { checkText } from '../core/value.js';
import { xmlEvents } from '../xlsx/reader/xml.js';
import { spreadsheet } from '../xlsx/xml.js';
import type { StagedArchive } from './staged-archive.js';

export type StringEvent = { index: number; text: SharedString };

export async function readPackage(
  { entries }: StagedArchive,
  budget: Budget,
  cacheStyles: boolean,
) {
  // Package resolves internal targets using part existence. Only load the small
  // metadata parts it needs. Worksheet and shared-string XML use pull streams.
  const parts = new Map<string, Uint8Array>();
  const empty = new Uint8Array();
  for (const name of entries.keys()) parts.set(name, empty);
  const entry = (name: string) => entries.get(name) ?? invalid('PACKAGE');
  async function load(name: string) {
    const bytes = await partBytes(entry(name), budget);
    parts.set(name, bytes);
    return bytes;
  }
  for (const name of ['[Content_Types].xml', relsPath('')]) if (parts.has(name)) await load(name);
  const pkg = new Package(parts, budget);
  const { workbook } = pkg;
  await load(workbook);
  const workbookRelsPath = relsPath(workbook);
  if (parts.has(workbookRelsPath)) await load(workbookRelsPath);
  const book = pkg.read(workbook, 'workbook');

  const records: Readonly<Relationship>[] = [];
  const rels = pkg.relationships(workbook, (record) => records.push(record));
  const stylesPath = first(rels, 'styles'),
    stringsPath = first(rels, 'sharedStrings');
  let styleTable: ReturnType<typeof streamStyles> | undefined;
  if (stylesPath && cacheStyles) {
    const bytes = await load(stylesPath);
    const root = styleSheet(pkg, stylesPath, budget);
    styleTable = budget.run(() => streamStyles({ root, bytes }));
    parts.set(stylesPath, empty);
  }
  const metadataPath = first(rels, 'sheetMetadata');
  if (metadataPath) await load(metadataPath);
  const dynamicCells = pkg.dynamicCells();
  const { tabs, relationships } = catalog(book, rels, budget);
  const metadata = workbookPart(book, budget);
  async function links(tab: Tab) {
    const path = relsPath(tab.path);
    const bytes = await load(path);
    const rels = pkg.relationships(tab.path);
    // Keep the part discoverable without retaining every sheet's XML in the package.
    parts.set(path, empty);
    return { bytes, rels };
  }
  async function* strings() {
    if (!stringsPath) return;
    let count = 0;
    for await (const batch of xmlEvents<StringEvent>(
      partChunks(entry(stringsPath), budget),
      budget,
      'sst',
      spreadsheet,
      (emit) => (node, _parent, section) => {
        if (node !== section) return false;
        if (node.name !== 'si' || node.uri !== spreadsheet) return true;
        budget.take('maxSharedStrings');
        const text = readString(node, true);
        if (typeof text === 'string') checkText(text);
        emit({ index: count++, text });
        return true;
      },
    ))
      yield* batch;
  }
  return {
    workbook,
    workbookRelsPath,
    workbookRels: Object.freeze(records),
    stylesPath,
    stringsPath,
    tabs,
    relationships,
    links,
    strings,
    styles: styleTable?.styles ?? [],
    styleView: styleTable?.view,
    defaultFont: styleTable?.defaultFont,
    metadata,
    dynamicCells,
  };
}
