export interface Color {
  readonly argb: string;
}
export interface Font {
  readonly name?: string;
  readonly size?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly color?: Color;
}

export interface Fill {
  readonly type: 'pattern';
  readonly pattern: 'solid';
  readonly fgColor: Color;
}

export interface Alignment {
  readonly horizontal?: 'left' | 'center' | 'right' | 'justify';
  readonly vertical?: 'top' | 'middle' | 'bottom';
  readonly wrapText?: boolean;
}

export interface CellStyle {
  readonly numFmt?: string | undefined;
  readonly font?: Font | undefined;
  readonly fill?: Fill | undefined;
  readonly alignment?: Alignment | undefined;
}

function color({ argb }: Color): Color {
  if (typeof argb !== 'string' || !/^[0-9a-f]{8}$/i.test(argb))
    throw new RangeError('Expected eight hexadecimal ARGB digits');
  return Object.freeze({ argb: argb.toUpperCase() });
}

function checkString(value: string, limit: number): void {
  if (typeof value !== 'string' || !value.isWellFormed() || !value || value.length > limit)
    throw new RangeError(`Expected a style string of 1 to ${limit} characters`);
}

export const defaultStyle: CellStyle = Object.freeze({});

export function copyStyle({ numFmt, font, fill, alignment }: CellStyle): CellStyle {
  if (numFmt !== undefined) checkString(numFmt, 255);
  if (font) {
    if (font.name !== undefined) checkString(font.name, 31);
    if (
      font.size !== undefined &&
      (!Number.isFinite(font.size) || font.size < 1 || font.size > 409)
    )
      throw new RangeError('Invalid font size');
    font = Object.freeze({ ...font, ...(font.color && { color: color(font.color) }) });
  }
  if (fill) {
    if (fill.type !== 'pattern' || fill.pattern !== 'solid')
      throw new TypeError('Only solid pattern fills are supported');
    fill = Object.freeze({ type: 'pattern', pattern: 'solid', fgColor: color(fill.fgColor) });
  }
  if (alignment) {
    const { horizontal, vertical } = alignment;
    if (horizontal !== undefined && !['left', 'center', 'right', 'justify'].includes(horizontal))
      throw new RangeError('Invalid horizontal alignment');
    if (vertical !== undefined && !['top', 'middle', 'bottom'].includes(vertical))
      throw new RangeError('Invalid vertical alignment');
    alignment = Object.freeze({ ...alignment });
  }
  return Object.freeze({ numFmt, font, fill, alignment });
}
