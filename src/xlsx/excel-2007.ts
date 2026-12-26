import { child, type XmlNode } from './reader/node.js';

// Excel 2007 leaves out what a chart does not need. Later versions wrote these elements
// always and took over the defaults of the standard, which hide the axes, for example.
// So a chart has its old meaning only in a workbook that names the old version.
// Files of XlsxWriter show that newer content works in such a workbook too.

/** Whether the properties or the workbook part name Excel 2007. */
export function isExcel2007(properties: XmlNode | undefined, workbook: XmlNode): boolean {
  const version = properties && child(properties, 'AppVersion')?.text;
  return !!version?.startsWith('12.') || child(workbook, 'fileVersion')?.attrs.lastEdited === '4';
}

export const excel2007 = {
  properties: '<Application>Microsoft Excel</Application><AppVersion>12.0000</AppVersion>',
  workbook: '<fileVersion appName="xl" lastEdited="4" lowestEdited="4" rupBuild="4505"/>',
};
