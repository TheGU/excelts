import type { Cell } from '../core/cell.js';
import type { Worksheet } from '../core/worksheet.js';
import { declaration, spreadsheet, escapeText, escapeAttribute, officeRels } from './xml.js';
import type { SharedStrings } from './shared-strings.js';

import type { Styles } from './styles.js';
import { dateSerial } from './date.js';

interface ExportContext {
  links: string[];
  relationships: string[];
  strings: SharedStrings;
  styles: Styles;
  date1904: boolean;
}

function cellXml({ address, value, style }: Cell, context: ExportContext): string {
  const { strings, styles, date1904, links, relationships } = context;
  let formula = '';
  if (value && typeof value === 'object' && !(value instanceof Date)) {
    if ('formula' in value) {
      formula = `<f>${escapeText(value.formula)}</f>`;
      value = value.result ?? null;
    } else if ('hyperlink' in value) {
      const id = `rId${links.length + 1}`;
      const tip = value.tooltip === undefined ? '' : ` tooltip="${escapeAttribute(value.tooltip)}"`;
      links.push(`<hyperlink ref="${address}" r:id="${id}"${tip}/>`);
      // Relationship targets are URIs, not OOXML strings.
      const target = value.hyperlink
        .replaceAll('&', '&amp;')
        .replaceAll('"', '&quot;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;');
      relationships.push(
        `<Relationship Id="${id}" Type="${officeRels}/hyperlink" Target="${target}" TargetMode="External"/>`,
      );
      value = value.text;
    }
  }
  const index = styles.indexOf(style, value instanceof Date);
  const attrs = `r="${address}"` + (index ? ` s="${index}"` : '');
  if (value === null) {
    if (formula) return `<c ${attrs}>${formula}</c>`;
    return index ? `<c ${attrs}/>` : '';
  }
  if (typeof value === 'object' && 'error' in value)
    return `<c ${attrs} t="e">${formula}<v>${value.error}</v></c>`;
  if (typeof value === 'object' && 'richText' in value)
    return `<c ${attrs} t="s"><v>${strings.indexOf(value)}</v></c>`;
  if (typeof value === 'string') {
    if (formula) return `<c ${attrs} t="str">${formula}<v>${escapeText(value)}</v></c>`;
    return `<c ${attrs} t="s"><v>${strings.indexOf(value)}</v></c>`;
  }
  if (typeof value === 'boolean') return `<c ${attrs} t="b">${formula}<v>${value ? 1 : 0}</v></c>`;
  const number = value instanceof Date ? dateSerial(value, date1904) : value;
  return `<c ${attrs}>${formula}<v>${number}</v></c>`;
}

export function worksheetXml(sheet: Worksheet, context: ExportContext): string {
  const xml = [declaration, `<worksheet xmlns="${spreadsheet}" xmlns:r="${officeRels}">`];
  xml.push(`<dimension ref="${sheet.dimensions.range}"/>`);
  const view = sheet.views[0];
  if (view) {
    const { xSplit, ySplit, topLeftCell } = view;
    const active = xSplit ? (ySplit ? 'bottomRight' : 'topRight') : 'bottomLeft';
    const x = xSplit ? ` xSplit="${xSplit}"` : '';
    const y = ySplit ? ` ySplit="${ySplit}"` : '';
    xml.push(
      '<sheetViews><sheetView workbookViewId="0">',
      `<pane${x}${y} topLeftCell="${topLeftCell}" activePane="${active}" state="frozen"/>`,
      `<selection pane="${active}" activeCell="${topLeftCell}" sqref="${topLeftCell}"/>`,
      '</sheetView></sheetViews>',
    );
  }
  const columns: string[] = [];
  sheet.columns.forEach(({ width }, index) => {
    if (width !== undefined) {
      const col = index + 1;
      columns.push(`<col min="${col}" max="${col}" width="${width}" customWidth="1"/>`);
    }
  });
  if (columns.length) xml.push('<cols>', columns.join(''), '</cols>');
  xml.push('<sheetData>');
  for (const row of sheet.allocatedRows()) {
    const cells = row
      .allocatedCells()
      .map((cell) => (cell.master === cell ? cellXml(cell, context) : ''))
      .join('');
    const height = row.height === undefined ? '' : ` ht="${row.height}" customHeight="1"`;
    if (cells || height) xml.push(`<row r="${row.number}"${height}>${cells}</row>`);
  }
  xml.push('</sheetData>');
  const merges = sheet.mergedRanges;
  if (merges.length) {
    xml.push(`<mergeCells count="${merges.length}">`);
    for (const merge of merges) xml.push(`<mergeCell ref="${merge.range}"/>`);
    xml.push('</mergeCells>');
  }
  if (context.links.length) xml.push('<hyperlinks>', context.links.join(''), '</hyperlinks>');
  xml.push('</worksheet>');
  return xml.join('');
}
