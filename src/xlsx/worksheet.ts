import type { Cell } from '../core/cell.js';
import type { Worksheet } from '../core/worksheet.js';
import { declaration, spreadsheet } from './xml.js';
import type { SharedStrings } from './shared-strings.js';

import type { Styles } from './styles.js';
import { dateSerial } from './date.js';

interface ExportContext {
  strings: SharedStrings;
  styles: Styles;
  date1904: boolean;
}

function cellXml(
  { address, value, style }: Cell,
  { strings, styles, date1904 }: ExportContext,
): string {
  const index = styles.indexOf(style, value instanceof Date);
  const attrs = `r="${address}"` + (index ? ` s="${index}"` : '');
  if (value === null) return index ? `<c ${attrs}/>` : '';
  if (typeof value === 'string') return `<c ${attrs} t="s"><v>${strings.indexOf(value)}</v></c>`;
  if (typeof value === 'boolean') return `<c ${attrs} t="b"><v>${value ? 1 : 0}</v></c>`;
  return `<c ${attrs}><v>${value instanceof Date ? dateSerial(value, date1904) : value}</v></c>`;
}

export function worksheetXml(sheet: Worksheet, context: ExportContext): string {
  const xml = [declaration, `<worksheet xmlns="${spreadsheet}">`];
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
  xml.push('</worksheet>');
  return xml.join('');
}
