import {
  slotRange,
  type AttributeSlot,
  type CellsSlot,
  type KeptKind,
} from '../../core/preserved.js';
import type { CellStyle } from '../../core/style.js';
import { drawnDiagram, keptFacts } from '../kept-kinds.js';
import { chartMain, drawingMain, officeRels, spreadsheet } from '../xml.js';
import { invalid, type Budget } from './budget.js';
import type { CaptureRules } from './capture.js';
import type { XmlAttribute, XmlNode } from './node.js';

// Other objects, such as slicers and web extensions, need parts that are left out.
const graphics = new Set([
  chartMain,
  'http://schemas.microsoft.com/office/drawing/2014/chartex',
  'http://schemas.openxmlformats.org/drawingml/2006/diagram',
]);

const charts = [keptFacts.chart, keptFacts.chartEx].map(({ markup }) => markup?.uri);
// Labels and filtered series of Excel 2013.
const chart2013 = 'http://schemas.microsoft.com/office/drawing/2012/chart';

/** Notes what markup refers to, and refuses objects that need more than what is kept. */
export class ReferenceRules implements CaptureRules {
  readonly references = new Set<string>();

  attribute(
    attribute: XmlAttribute,
    element: XmlNode,
  ): AttributeSlot | CellsSlot | null | undefined {
    const { name, uri, value } = attribute;
    // The cell whose text a shape shows.
    if (name === 'textlink' && element.name === 'sp' && value)
      return { slot: 'cells', role: 'formula', attribute: name, text: value };
    // An empty ID is the default of a picture and names no relationship.
    if (uri !== officeRels || !value) return undefined;
    // The printer settings of a chart depend on one computer.
    if (element.name === 'pageSetup' && charts.includes(element.uri)) return null;
    this.references.add(value);
    return this.reference(name, value);
  }
  formula({ name, uri }: XmlNode): boolean {
    return charts.includes(uri)
      ? name === 'f' || name === 'nf'
      : uri === chart2013 && (name === 'f' || name === 'sqref');
  }
  /** What stands for an ID. A part keeps its own IDs, and a drawing numbers them again. */
  protected reference(_attribute: string, _id: string): AttributeSlot | undefined {
    return undefined;
  }
  element(node: XmlNode, parent: XmlNode | undefined): 'omit' | 'replace' | undefined {
    // A form control or an embedded object behind the shape.
    if (node.name === 'compatExt') invalid('UNSUPPORTED');
    if (node.name === 'graphicData' && node.uri === drawingMain && !graphics.has(node.attrs.uri!))
      invalid('UNSUPPORTED');
    // The frame of a chart or SmartArt only names the parts that hold it.
    if (parent?.name === 'graphicData' && parent.uri === drawingMain && graphics.has(node.uri))
      if (!Object.entries(node.attrs).some(([name, value]) => name.startsWith('r:') && value))
        invalid('UNSUPPORTED');
    // The pictures in the header of a printed chart.
    if (node.name === 'legacyDrawingHF' && charts.includes(node.uri)) return 'omit';
    return undefined;
  }
  close({ name, uri, text }: XmlNode): void {
    // Such a number names a link to another workbook. Links are left out.
    if (name === 'f' && charts.includes(uri) && /\[[1-9]\d*\]/.test(text)) invalid('UNSUPPORTED');
  }
  /** Runs at the end of the part. */
  finish(): void {}
}

/** The data of SmartArt also refers to a part of the drawing around it. */
class DiagramRules extends ReferenceRules {
  override attribute(attribute: XmlAttribute, element: XmlNode) {
    const { name, value } = attribute;
    if (name === 'relId' && element.name === 'dataModelExt' && element.uri === drawnDiagram)
      return { slot: 'relationship', attribute: name, id: value } as const;
    return super.attribute(attribute, element);
  }
}

/** The styles that a part can name by number. */
export interface StyleTables {
  /** The number formats that the file adds to the built-in ones. */
  readonly numberFormats: ReadonlyMap<number, string>;
  readonly differentials: readonly CellStyle[];
}
const firstOwnFormat = 164;

/** What a pivot table or its cache says about itself, for getPivotTables. */
export class PivotRecord {
  name: string | undefined;
  location: string | undefined;
  source: Readonly<Record<string, string>> | undefined;
  /** Names of the cache fields. */
  readonly fields: string[] = [];
  /** Field numbers of each axis, and the data fields. */
  readonly rows: string[] = [];
  readonly columns: string[] = [];
  readonly filters: string[] = [];
  readonly values: Readonly<Record<string, string>>[] = [];

  read({ name, attrs }: XmlNode, parent: XmlNode | undefined): void {
    if (name === 'pivotTableDefinition') this.name = attrs.name;
    else if (name === 'location') this.location = attrs.ref;
    else if (name === 'worksheetSource') this.source = attrs;
    else if (name === 'cacheField') this.fields.push(attrs.name ?? '');
    else if (name === 'dataField') this.values.push(attrs);
    else if (name === 'pageField') this.filters.push(attrs.fld ?? '');
    else if (name === 'field' && parent?.name === 'rowFields') this.rows.push(attrs.x ?? '');
    else if (name === 'field' && parent?.name === 'colFields') this.columns.push(attrs.x ?? '');
  }
}

/** Pivot tables and caches name styles by numbers that the writer assigns again. */
export class PivotRules extends ReferenceRules {
  readonly record = new PivotRecord();
  // Whether the part has what Excel cannot do without.
  #complete;
  constructor(
    kind: KeptKind,
    private readonly budget: Budget,
    private readonly styles: StyleTables,
  ) {
    super();
    this.#complete = kind === 'pivotCacheRecords';
  }
  override attribute(attribute: XmlAttribute, element: XmlNode) {
    const { name, value } = attribute;
    const id = Number(value);
    if (name === 'cacheId' && element.name === 'pivotTableDefinition') {
      if (!/^\d+$/.test(value) || id >= 2 ** 32) invalid('PACKAGE');
      this.#complete = true;
      return { slot: 'cache', attribute: name, id } as const;
    }
    if (name === 'ref' && element.uri === spreadsheet && slotRange(value)) {
      const cells = { slot: 'cells', attribute: name, text: value } as const;
      const { sheet } = element.attrs;
      if (element.name === 'location') {
        // A blank row lies between the filters and the table.
        const filters = Number(element.attrs.rowPageCount);
        const above = Number.isSafeInteger(filters) && filters > 0 ? filters + 1 : 0;
        return { ...cells, role: 'place', ...(above && { above }) } as const;
      }
      if (['worksheetSource', 'rangeSet'].includes(element.name) && sheet)
        return { ...cells, role: 'source', sheet } as const;
    }
    if (name === 'numFmtId' && id >= firstOwnFormat) {
      const code = this.styles.numberFormats.get(id);
      return code === undefined ? null : ({ slot: 'numberFormat', attribute: name, code } as const);
    }
    if (name === 'dxfId') {
      const style = this.styles.differentials[id];
      if (!style) return null;
      this.budget.take('maxStyles');
      return { slot: 'differential', attribute: name, style } as const;
    }
    return super.attribute(attribute, element);
  }
  override element(node: XmlNode, parent: XmlNode | undefined) {
    if (node.uri === spreadsheet) {
      this.record.read(node, parent);
      // They name rules of the sheet by a priority that the writer assigns again.
      if (node.name === 'conditionalFormats') return 'omit';
      if (node.name === 'cacheSource') {
        // A connection or the data model.
        if (node.attrs.type === 'external') invalid('UNSUPPORTED');
        this.#complete = true;
      }
    }
    return super.element(node, parent);
  }
  override finish(): void {
    if (!this.#complete) invalid('PACKAGE');
  }
}

export function partRules(kind: KeptKind, budget: Budget, styles: StyleTables): ReferenceRules {
  if (kind === 'diagramData') return new DiagramRules();
  if (kind.startsWith('pivot')) return new PivotRules(kind, budget, styles);
  return new ReferenceRules();
}
