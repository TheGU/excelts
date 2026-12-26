import type { KeptKind } from '../core/preserved.js';
import { drawingMain, officeRels, spreadsheet } from './xml.js';

const office = 'application/vnd.openxmlformats-officedocument.';
const chart = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const diagram = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
export const drawnDiagram = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const chartStyle = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
const microsoftRels = 'http://schemas.microsoft.com/office/2011/relationships';

interface PackageFacts {
  /** The relationship type that leads to the part. */
  readonly type: string;
  /** The folder and name below xl/, before the number of the part. */
  readonly path: string;
  /** Absent for bytes, whose type depends on the extension. */
  readonly markup?: {
    readonly contentType: string;
    readonly uri: string;
    readonly root: string;
  };
}

/** How each kind of kept part appears in a package. Nothing here comes from a file. */
export const keptFacts: Readonly<Record<KeptKind, PackageFacts>> = {
  chart: {
    type: officeRels + '/chart',
    path: 'charts/chart',
    markup: { contentType: office + 'drawingml.chart+xml', uri: chart, root: 'chartSpace' },
  },
  chartEx: {
    type: 'http://schemas.microsoft.com/office/2014/relationships/chartEx',
    path: 'charts/chartEx',
    markup: {
      contentType: 'application/vnd.ms-office.chartex+xml',
      uri: 'http://schemas.microsoft.com/office/drawing/2014/chartex',
      root: 'chartSpace',
    },
  },
  chartUserShapes: {
    type: officeRels + '/chartUserShapes',
    path: 'drawings/chartShapes',
    markup: { contentType: office + 'drawingml.chartshapes+xml', uri: chart, root: 'userShapes' },
  },
  chartStyle: {
    type: microsoftRels + '/chartStyle',
    path: 'charts/style',
    markup: {
      contentType: 'application/vnd.ms-office.chartstyle+xml',
      uri: chartStyle,
      root: 'chartStyle',
    },
  },
  chartColorStyle: {
    type: microsoftRels + '/chartColorStyle',
    path: 'charts/colors',
    markup: {
      contentType: 'application/vnd.ms-office.chartcolorstyle+xml',
      uri: chartStyle,
      root: 'colorStyle',
    },
  },
  themeOverride: {
    type: officeRels + '/themeOverride',
    path: 'theme/themeOverride',
    markup: {
      contentType: office + 'themeOverride+xml',
      uri: drawingMain,
      root: 'themeOverride',
    },
  },
  diagramData: {
    type: officeRels + '/diagramData',
    path: 'diagrams/data',
    markup: { contentType: office + 'drawingml.diagramData+xml', uri: diagram, root: 'dataModel' },
  },
  diagramLayout: {
    type: officeRels + '/diagramLayout',
    path: 'diagrams/layout',
    markup: {
      contentType: office + 'drawingml.diagramLayout+xml',
      uri: diagram,
      root: 'layoutDef',
    },
  },
  diagramQuickStyle: {
    type: officeRels + '/diagramQuickStyle',
    path: 'diagrams/quickStyle',
    markup: { contentType: office + 'drawingml.diagramStyle+xml', uri: diagram, root: 'styleDef' },
  },
  diagramColors: {
    type: officeRels + '/diagramColors',
    path: 'diagrams/colors',
    markup: {
      contentType: office + 'drawingml.diagramColors+xml',
      uri: diagram,
      root: 'colorsDef',
    },
  },
  diagramDrawing: {
    type: 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
    path: 'diagrams/drawing',
    markup: {
      contentType: 'application/vnd.ms-office.drawingml.diagramDrawing+xml',
      uri: drawnDiagram,
      root: 'drawing',
    },
  },
  package: { type: officeRels + '/package', path: 'embeddings/workbook' },
  pivotTable: {
    type: officeRels + '/pivotTable',
    path: 'pivotTables/pivotTable',
    markup: {
      contentType: office + 'spreadsheetml.pivotTable+xml',
      uri: spreadsheet,
      root: 'pivotTableDefinition',
    },
  },
  pivotCacheDefinition: {
    type: officeRels + '/pivotCacheDefinition',
    path: 'pivotCache/pivotCacheDefinition',
    markup: {
      contentType: office + 'spreadsheetml.pivotCacheDefinition+xml',
      uri: spreadsheet,
      root: 'pivotCacheDefinition',
    },
  },
  pivotCacheRecords: {
    type: officeRels + '/pivotCacheRecords',
    path: 'pivotCache/pivotCacheRecords',
    markup: {
      contentType: office + 'spreadsheetml.pivotCacheRecords+xml',
      uri: spreadsheet,
      root: 'pivotCacheRecords',
    },
  },
  image: { type: officeRels + '/image', path: 'media/picture' },
};

const kinds = new Map(Object.entries(keptFacts).map(([kind, { type }]) => [type, kind]));
/** The kind of part that a relationship type outside the Office namespace leads to. */
export function vendorRelationship(type: string): string {
  return kinds.get(type) ?? '';
}

/** Embedded bytes are not read, so only a workbook without macros is kept. */
export const embeddedWorkbook = {
  extension: 'xlsx',
  contentType: office + 'spreadsheetml.sheet',
};
