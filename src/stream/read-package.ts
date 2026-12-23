import { directory, partBytes, partChunks } from '../xlsx/reader/archive.js';
import { type Budget, invalid } from '../xlsx/reader/budget.js';
import { catalog, styleSheet, type Tab } from '../xlsx/reader/catalog.js';
import { workbookPart, type Relationship } from '../xlsx/reader/parts.js';
import { Package, single } from '../xlsx/reader/package.js';
import { relsPath } from '../xlsx/reader/paths.js';
import { streamStyles } from '../xlsx/reader/styles.js';
import { readString, type SharedString } from '../xlsx/reader/values.js';
import { checkText } from '../core/value.js';
import { xmlEvents } from '../xlsx/reader/xml.js';
import { spreadsheet } from '../xlsx/xml.js';

export type StringEvent = { index: number; text: SharedString };
type Archive = Awaited<ReturnType<typeof directory>>;

export async function readPackage({ entries }: Archive, budget: Budget, cacheStyles: boolean) {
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
  await load('[Content_Types].xml');
  const pkg = new Package(parts, budget);
  await load(relsPath(''));
  const root = pkg.relationships('', ['officeDocument', 'core-properties', 'extended-properties']);
  const workbook = single(root, 'officeDocument') ?? invalid('PACKAGE');
  await load(workbook);
  const workbookRelsPath = relsPath(workbook);
  await load(workbookRelsPath);
  const book = pkg.read(workbook, 'workbook');

  const records: Readonly<Relationship>[] = [];
  const rels = pkg.relationships(
    workbook,
    ['styles', 'sharedStrings', 'worksheet', 'theme'],
    (record) => records.push(record),
  );
  const stylesPath = single(rels, 'styles'),
    stringsPath = single(rels, 'sharedStrings');
  let styleTable: ReturnType<typeof streamStyles> | undefined;
  if (stylesPath && cacheStyles) {
    const bytes = await load(stylesPath);
    styleTable = streamStyles({ root: styleSheet(pkg, stylesPath, budget), bytes });
    parts.set(stylesPath, empty);
  }
  if (stringsPath) pkg.checkType(stringsPath, 'sst');
  const { tabs, relationships } = catalog(pkg, book, rels, budget);
  const metadata = workbookPart(book, budget);
  async function links(tab: Tab) {
    const path = relsPath(tab.path);
    const bytes = await load(path);
    const rels = pkg.relationships(tab.path, [
      'hyperlink',
      'table',
      'comments',
      'vmlDrawing',
      'drawing',
      'image',
    ]);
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
      (emit) => (node, parent, section) => {
        if (node !== section) return false;
        if (node.name !== 'si' || parent.name !== 'sst' || node.uri !== spreadsheet) invalid();
        budget.take('maxSharedStrings');
        const text = readString(node);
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
    metadata,
  };
}
