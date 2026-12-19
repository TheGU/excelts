import type { ValueType } from '../../core/enums.js';
import type { ImageRange, ImagePosition } from '../../core/image.js';
import type { CellStyle } from '../../core/style.js';
import type { WorksheetState } from '../../core/worksheet.js';
import type { PartName, PartSheet, Relationship } from './parts.js';
import type { SharedString } from './values.js';

export interface Styled {
  styleId?: number;
  style?: CellStyle;
}
export interface Differential {
  dxfId?: number;
  style?: CellStyle;
}
interface Ref {
  rId: string;
}
export interface Note {
  ref: string;
  note: Record<string, unknown>;
}
interface Table {
  name: string;
  columns: (Differential & { name?: string })[];
}
interface Picture extends Ref {
  hyperlinks?: { rId?: string; hyperlink?: string; tooltip?: string };
}
interface Placement {
  type: 'image' | 'background';
  imageId: number;
  range?: ImagePosition | ImageRange;
  hyperlinks?: Picture['hyperlinks'];
}
export interface Cell extends Styled {
  address: string;
  type: ValueType;
  value?: unknown;
  result?: unknown;
  si?: number | string;
  formula?: string;
  shareType?: 'shared' | 'array';
  ref?: string;
  sharedFormula?: string;
  comment?: Note;
  hyperlink?: string;
  text?: unknown;
}
interface Row extends Styled {
  number: number;
  cells?: (Cell | null)[];
}
export interface Sheet {
  sheetNo: number | string;
  id?: number;
  name?: string;
  state?: WorksheetState | undefined;
  pageSetup?: { printArea?: string; printTitlesRow?: string; printTitlesColumn?: string };
  rows?: (Row | null)[];
  cols?: (Styled & { min: number; max: number; width?: number })[] | null;
  hyperlinks?: (Ref & { address: string })[] | null;
  drawing?: Ref | null;
  background?: Ref | null;
  media?: Placement[];
  tables?: (Ref | Table)[] | null;
  conditionalFormattings?: { rules: Differential[] }[];
}

/** Trusted parser records, including optional synchronous lookup providers.
 * Use read or load for untrusted package input. */
export interface XlsxReconcileModel {
  properties?: { date1904?: boolean };
  sheets: PartSheet[] | undefined;
  definedNames?: PartName[];
  worksheets?: Sheet[];
  worksheetHash?: Record<string, Sheet>;
  workbookRels?: Relationship[];
  worksheetRels?: Record<number, Relationship[]>;
  sharedStrings?:
    { values: SharedString[]; count?: number } | { getString(index: number): SharedString };
  styles?: { getStyleModel(id: number): CellStyle; getDxfStyle?(id: number): CellStyle };
  tables?: Record<string, Table>;
  media?: {
    index?: number;
    name?: string;
    extension?: string;
    type?: string;
    buffer?: Uint8Array;
  }[];
  mediaIndex?: Record<string, number>;
  drawingRels?: Record<string, Relationship[]>;
  drawings?: Record<string, { anchors: { picture: Picture; range: ImagePosition | ImageRange }[] }>;
  comments?: Record<string, { comments: Note[] }>;
  vmlDrawings?: Record<string, { comments: Record<string, unknown>[] }>;
  globalRels?: unknown;
  sheetDefs?: unknown;
}
