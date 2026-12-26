import type { KeptKind } from '../core/preserved.js';
import { drawingMain, officeRels } from './xml.js';

const office = 'application/vnd.openxmlformats-officedocument.';
const chart = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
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
  package: { type: officeRels + '/package', path: 'embeddings/workbook' },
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
