import type { DocumentInput } from '../../platform/streams.js';
import { isNameFormula } from '../../core/name-formula.js';
import { reconcile } from './reconcile.js';
import { promised } from '../../promise.js';
import type { WorksheetState } from '../../core/worksheet.js';
import { nameAttributes, references } from '../names.js';
import type { DefinedNamesRanges } from '../../core/defined-names.js';
import { readBookViews, type WorkbookView } from '../workbook-views.js';
import { spreadsheet, decodeText } from '../xml.js';
import { Budget, invalid, type XlsxReadOptions } from './budget.js';
import { uses1904 } from './catalog.js';
import { child, children, type XmlNode } from './node.js';
import { index } from './sheet.js';
import { readString, type SharedString } from './values.js';
import { partBytes, xmlDecoder } from './xml.js';

type Source = DocumentInput<Uint8Array | string>;
export interface Relationship {
  Id: string;
  Type: string;
  Target: string;
  TargetMode?: string;
}
export interface PartSheet {
  id: number;
  name: string;
  rId: string;
  state?: WorksheetState | undefined;
}
export interface PartName extends DefinedNamesRanges {
  localSheetId?: number;
}
export interface WorkbookPart {
  sheets: PartSheet[] | undefined;
  views: WorkbookView[] | undefined;
  properties: { date1904?: boolean };
  calcProperties: Record<string, never>;
  definedNames?: PartName[];
}

const relationships = 'http://schemas.openxmlformats.org/package/2006/relationships';

// Decode a single OOXML part. Callers get its raw records without resolving
// paths, fetching targets, or publishing a partial workbook.
async function readPart(
  source: Source,
  budget: Budget,
  name: string,
  consume: Parameters<typeof xmlDecoder>[1],
): Promise<XmlNode> {
  const uri = name === 'Relationships' ? relationships : spreadsheet;
  const decoder = xmlDecoder(budget, consume, { name, uri });
  for await (const bytes of partBytes(source, budget)) {
    for (let i = 0; i < bytes.length; i += 4096) decoder.write(bytes.subarray(i, i + 4096));
  }
  return decoder.finish();
}

async function parseRels(source: Source, options?: XlsxReadOptions) {
  const budget = new Budget(options);
  const records: Relationship[] = [];
  await readPart(source, budget, 'Relationships', (node, parent) => {
    if (
      parent.name !== 'Relationships' ||
      node.uri !== relationships ||
      node.name !== 'Relationship'
    )
      invalid('PACKAGE');
    budget.take('maxRelationships');
    const { Id, Type, Target } = node.attrs;
    if (!Id || !Type || !Target) invalid('PACKAGE');
    records.push(Object.assign(node.attrs, { Id, Type, Target }));
    return true;
  });
  return records;
}

async function parseSharedStrings(source: Source, options?: XlsxReadOptions) {
  const budget = new Budget(options);
  const values: SharedString[] = [];
  await readPart(source, budget, 'sst', (node, parent) => {
    if (parent.name !== 'sst' || parent.uri !== spreadsheet) return false;
    if (node.name !== 'si' || node.uri !== spreadsheet) invalid('UNSUPPORTED');
    budget.take('maxSharedStrings');
    values.push(readString(node));
    return true;
  });
  return { values, count: values.length };
}

function sheetRecord({ attrs }: XmlNode): PartSheet {
  const { name, sheetId, state, 'r:id': rId } = attrs;
  const id = index(sheetId);
  if (!id || id > 0xffffffff || !name || !rId) invalid();
  if (state !== undefined && state !== 'hidden' && state !== 'visible' && state !== 'veryHidden')
    invalid();
  return { name: decodeText(name), id, state, rId };
}

function partViews(root: XmlNode): WorkbookView[] | undefined {
  if (!child(root, 'bookViews')) return undefined;
  try {
    return readBookViews(root);
  } catch (error) {
    if (error instanceof RangeError) invalid();
    throw error;
  }
}

async function parseWorkbook(source: Source, options?: XlsxReadOptions): Promise<WorkbookPart> {
  const budget = new Budget(options);
  const root = await readPart(source, budget, 'workbook', (node, parent) => {
    if (node.name === 'sheet' && parent.name === 'sheets') budget.take('maxWorksheets');
    return false;
  });
  return workbookPart(root, budget);
}

// The streaming package reader already decoded this tree and counted its tabs.
export function workbookPart(root: XmlNode, budget: Budget): WorkbookPart {
  const sheets = child(root, 'sheets');
  const result: WorkbookPart = {
    sheets: sheets && children(sheets, 'sheet').map(sheetRecord),
    properties: child(root, 'workbookPr') ? { date1904: uses1904(root) } : {},
    views: partViews(root),
    calcProperties: {},
  };
  const names = child(root, 'definedNames');
  if (names)
    result.definedNames = children(names, 'definedName').map(({ attrs, text }) => {
      const name: PartName = {
        name: decodeText(attrs.name ?? invalid()),
        ranges: [],
        ...nameAttributes(attrs),
      };
      if (attrs.localSheetId !== undefined) name.localSheetId = index(attrs.localSheetId);
      const body = decodeText(text);
      for (const range of isNameFormula(body) ? [body] : references(body)) {
        budget.take('maxDefinedRanges');
        if (range) name.ranges.push(range);
      }
      return name;
    });
  budget.checkpoint();
  return result;
}

export const partReaders = {
  reconcile,
  parseRels: promised(parseRels),
  parseWorkbook: promised(parseWorkbook),
  parseSharedStrings: promised(parseSharedStrings),
};
export type PartReaders = typeof partReaders;
