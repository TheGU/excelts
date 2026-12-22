// These currency, accounting, regional date and Thai formats have no
// single spelling. Retain the ID and let the spreadsheet choose the locale.
export function isLocaleFormat(id: number): boolean {
  return (
    (id >= 5 && id <= 8) ||
    (id >= 27 && id <= 36) ||
    (id >= 41 && id <= 44) ||
    (id >= 50 && id <= 62) ||
    (id >= 67 && id <= 70) ||
    id === 81
  );
}

// Exact spellings matter. ExcelJS treats other spellings as custom formats.
const formats = new Map<number, string>([
  [0, 'General'],
  [1, '0'],
  [2, '0.00'],
  [3, '#,##0'],
  [4, '#,##0.00'],
  [9, '0%'],
  [10, '0.00%'],
  [11, '0.00E+00'],
  [12, '# ?/?'],
  [13, '# ??/??'],
  [14, 'mm-dd-yy'],
  [15, 'd-mmm-yy'],
  [16, 'd-mmm'],
  [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'],
  [19, 'h:mm:ss AM/PM'],
  [20, 'h:mm'],
  [21, 'h:mm:ss'],
  [22, 'm/d/yy "h":mm'],
  [37, '#,##0 ;(#,##0)'],
  [38, '#,##0 ;[Red](#,##0)'],
  [39, '#,##0.00 ;(#,##0.00)'],
  [40, '#,##0.00 ;[Red](#,##0.00)'],
  [45, 'mm:ss'],
  [46, '[h]:mm:ss'],
  [47, 'mmss.0'],
  [48, '##0.0E+0'],
  [49, '@'],
]);

const ids = new Map(Array.from(formats, ([id, code]) => [code, id] as const));

export function builtinFormatCode(id: number): string | undefined {
  return formats.get(id);
}

export function builtinFormatId(code: string): number | undefined {
  return ids.get(code);
}
