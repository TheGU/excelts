export const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
export const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const officeRels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const appProperties =
  'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
export const drawingMain = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const chartMain = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
/** The declarations on the root of a written drawing. */
export const drawingBindings: ReadonlyMap<string, string> = new Map([
  ['xmlns:xdr', drawingNs],
  ['xmlns:a', drawingMain],
  ['xmlns:r', officeRels],
]);

// ISO/IEC 29500 Strict files name the same vocabulary with other URIs. The
// readers compare Transitional names only. Any URI missing here stays unknown.
const strictRels = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const strict = new Map([
  ['http://purl.oclc.org/ooxml/spreadsheetml/main', spreadsheet],
  [strictRels, officeRels],
  // The standard spells the application properties in camel case. LibreOffice does not.
  ['http://purl.oclc.org/ooxml/officeDocument/extendedProperties', appProperties],
  ['http://purl.oclc.org/ooxml/officeDocument/extended-properties', appProperties],
  [strictRels + '/extendedProperties', officeRels + '/extended-properties'],
  ['http://purl.oclc.org/ooxml/drawingml/main', drawingMain],
  ['http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing', drawingNs],
]);

/** The Transitional name of a namespace. Other names stay as written. */
export function transitional(uri: string): string {
  return strict.get(uri) ?? uri;
}

/** The Office relationship name, such as worksheet, or an empty string for any other type. */
export function officeRelationship(type: string): string {
  // Records passed to a part reader directly can lack a type.
  const name = transitional(String(type));
  const base = [officeRels, strictRels].find((uri) => name.startsWith(uri + '/'));
  return base === undefined ? '' : name.slice(base.length + 1);
}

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

// Markup that came through the parser goes back as it was. OOXML escapes in it,
// such as _x000D_, are part of the text.
export function markupText(value: string): string {
  if (!/[&<>\r]/.test(value)) return value;
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('\r', '&#13;');
}

export function markupAttribute(value: string): string {
  return markupText(value)
    .replaceAll('"', '&quot;')
    .replaceAll('\n', '&#10;')
    .replaceAll('\t', '&#9;');
}

export function decodeText(s: string): string {
  return s.replace(/_x([0-9a-fA-F]{4})_/g, (_, hex: string) =>
    String.fromCharCode(parseInt(hex, 16)),
  );
}
