export const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
export const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const officeRels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

// Names on the ExcelJS XLSX constructor, including its spelling of ExtenderProperties.
export const relationshipTypes = Object.freeze({
  OfficeDocument: officeRels + '/officeDocument',
  Worksheet: officeRels + '/worksheet',
  CalcChain: officeRels + '/calcChain',
  SharedStrings: officeRels + '/sharedStrings',
  Styles: officeRels + '/styles',
  Theme: officeRels + '/theme',
  Hyperlink: officeRels + '/hyperlink',
  Image: officeRels + '/image',
  CoreProperties:
    'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  ExtenderProperties: officeRels + '/extended-properties',
  Comments: officeRels + '/comments',
  VmlDrawing: officeRels + '/vmlDrawing',
  Table: officeRels + '/table',
});

export function escapeText(value: string): string {
  return (
    value
      // UTF-8 has no half of a surrogate pair. ExcelJS writes U+FFFD too.
      .toWellFormed()
      // Protect literal OOXML escape sequences before encoding control characters.
      .replace(/_x(?=[0-9a-fA-F]{4}_)/g, '_x005F_x')
      .replace(
        /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g,
        (char) => `_x${char.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`,
      )
      .replaceAll('&', '&amp;')
      .replaceAll('<', '&lt;')
      .replaceAll('>', '&gt;')
      .replaceAll('\r', '&#13;')
  );
}

export function escapeAttribute(value: string): string {
  // XML processors normalize literal whitespace in attributes to spaces.
  return escapeText(value)
    .replaceAll('\n', '&#10;')
    .replaceAll('\t', '&#9;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&apos;');
}

export function decodeText(s: string): string {
  return s.replace(/_x([0-9a-fA-F]{4})_/g, (_, hex: string) =>
    String.fromCharCode(parseInt(hex, 16)),
  );
}
