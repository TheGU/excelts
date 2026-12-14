import type { Cell } from '../core/cell.js';
import type { Worksheet } from '../core/worksheet.js';
import { declaration, spreadsheet } from './xml.js';
import type { SharedStrings } from './shared-strings.js';

function cellXml({ address, value }: Cell, strings: SharedStrings): string {
  switch (typeof value) {
    case 'string':
      return `<c r="${address}" t="s"><v>${strings.indexOf(value)}</v></c>`;
    case 'boolean':
      return `<c r="${address}" t="b"><v>${value ? 1 : 0}</v></c>`;
    case 'number':
      return `<c r="${address}"><v>${value}</v></c>`;
    default:
      return '';
  }
}

export function worksheetXml(sheet: Worksheet, strings: SharedStrings): string {
  const xml = [declaration, `<worksheet xmlns="${spreadsheet}">`];
  const columns: string[] = [];
  sheet.columns.forEach(({ width }, index) => {
    if (width !== undefined) {
      const col = index + 1;
      columns.push(`<col min="${col}" max="${col}" width="${width}" customWidth="1"/>`);
    }
  });
  if (columns.length) xml.push('<cols>', columns.join(''), '</cols>');
  xml.push('<sheetData>');
  sheet.eachRow((row, number) => {
    xml.push(`<row r="${number}">`);
    row.eachCell((cell) => xml.push(cellXml(cell, strings)));
    xml.push('</row>');
  });
  xml.push('</sheetData></worksheet>');
  return xml.join('');
}
