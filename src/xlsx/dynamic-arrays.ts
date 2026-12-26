import { optional, XlsxReadError } from './reader/budget.js';
import type { XmlNode } from './reader/node.js';
import { child, children } from './reader/node.js';
import { declaration, spreadsheet } from './xml.js';

// A cell is a dynamic array formula when its cm attribute selects a record of
// the XLDAPR metadata type. XlsxWriter's metadata.py writes the same part.
const namespace = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';
const type = 'XLDAPR';

const schema = 'http://schemas.microsoft.com/office/spreadsheetml';
const behavior =
  'minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"';

/** The part has one record for all dynamic formulas, as cm="1", and one record
 * for each rich value, as vm="1" and up. XlsxWriter builds it the same way. */
export function sheetMetadata(dynamic: boolean, values: number): string {
  const namespaces =
    (values ? ` xmlns:xlrd="${schema}/2017/richdata"` : '') +
    (dynamic ? ` xmlns:xda="${namespace}"` : '');
  const types =
    (dynamic ? `<metadataType name="${type}" ${behavior} cellMeta="1"/>` : '') +
    (values ? `<metadataType name="XLRICHVALUE" ${behavior}/>` : '');
  const records = (record: (index: number) => string) =>
    Array.from({ length: values }, (_, i) => `<bk>${record(i)}</bk>`).join('');
  let future = '',
    cells = '';
  if (dynamic) {
    future += `<futureMetadata name="${type}" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>`;
    cells += '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>';
  }
  if (values) {
    future += `<futureMetadata name="XLRICHVALUE" count="${values}">${records((i) => `<extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst>`)}</futureMetadata>`;
    cells += `<valueMetadata count="${values}">${records((i) => `<rc t="${dynamic ? 2 : 1}" v="${i}"/>`)}</valueMetadata>`;
  }
  return `${declaration}<metadata xmlns="${spreadsheet}"${namespaces}><metadataTypes count="${Number(dynamic) + Number(values > 0)}">${types}</metadataTypes>${future}${cells}</metadata>`;
}

function isDynamic(record: XmlNode): boolean {
  const list = child(record, 'extLst');
  return !!list?.children.some((ext) =>
    ext.children.some(
      (item) =>
        item.uri === namespace &&
        item.name === 'dynamicArrayProperties' &&
        (item.attrs.fDynamic === '1' || item.attrs.fDynamic === 'true'),
    ),
  );
}

/** The cm values that mark a dynamic array formula. Other metadata is not kept.
 * An unusable part marks none, while exhausted budgets still stop the read. */
export function dynamicCells(parse: () => XmlNode): ReadonlySet<number> {
  let root: XmlNode | undefined;
  try {
    root = optional(parse);
  } catch (error) {
    if (!(error instanceof XlsxReadError && error.code === 'XML')) throw error;
  }
  const cells = new Set<number>();
  if (root?.name !== 'metadata' || root.uri !== spreadsheet) return cells;
  const types = child(root, 'metadataTypes');
  // Both kinds of index count the records before them: types from one, values from zero.
  const index = types
    ? children(types, 'metadataType').findIndex((item) => item.attrs.name === type) + 1
    : 0;
  const future = children(root, 'futureMetadata').find((item) => item.attrs.name === type);
  const values = future ? children(future, 'bk').map(isDynamic) : [];
  const records = child(root, 'cellMetadata');
  if (!index || !records) return cells;
  children(records, 'bk').forEach((record, i) => {
    const dynamic = children(record, 'rc').some(
      (item) => Number(item.attrs.t) === index && values[Number(item.attrs.v)],
    );
    if (dynamic) cells.add(i + 1);
  });
  return cells;
}
