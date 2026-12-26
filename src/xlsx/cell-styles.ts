import { decodeStyleModel, styleModel, type ModelStyle } from '../core/cell-model.js';
import { checkedStyleName, copyColor, type CellStyle } from '../core/style.js';
import { optional } from './reader/budget.js';
import { escapeAttribute } from './xml.js';

/** A cell style of a loaded file, such as Good or Percent. */
export interface NamedCellStyle {
  name: string;
  /** Identifies a built-in style, whose name depends on the language. */
  builtinId?: number;
  /** The outline level of a built-in row or column style. */
  iLevel?: number;
  hidden?: boolean;
  customBuiltin?: boolean;
  /** The style leaves an absent component to the cell. Normal always uses the default font. */
  style: CellStyle & Pick<ModelStyle, 'numFmtId'>;
}

const maxColors = 64;
/** The colors of a file that `indexed` refers to. */
export function checkedPalette(input: readonly string[]): string[] {
  if (!Array.isArray(input) || input.length > maxColors)
    throw new RangeError(`Expected up to ${maxColors} indexed colors`);
  return input.map((argb: unknown) => {
    if (typeof argb !== 'string' || !argb) throw new RangeError('Invalid indexed color');
    return copyColor({ argb }).argb!;
  });
}

function integer(value: number | undefined, max: number): boolean {
  return Number.isInteger(value) && value! >= 0 && value! <= max;
}
/** The built-in styles of the format end with Explanatory Text. */
export const isBuiltinStyle = (id: number | undefined) => integer(id, 53);
export const isStyleLevel = (level: number | undefined) => integer(level, 7);

/** The only cell style of a new workbook. */
export const ordinary: NamedCellStyle = {
  name: 'Normal',
  builtinId: 0,
  style: {
    numFmt: 'General',
    fill: { type: 'pattern', pattern: 'none' },
    border: {},
    alignment: {},
    protection: {},
  },
};

/** A valid list starts with Normal and has no two equal names. Applications repair
 * a file without either. The entries of a file that break this are dropped.
 * The result is undefined for the list of a new workbook. */
export function checkedCellStyles(input: readonly NamedCellStyle[], drop = false) {
  if (!Array.isArray(input)) throw new TypeError('Expected a list of cell styles');
  const check = (entry: NamedCellStyle): NamedCellStyle => {
    const { name, builtinId, iLevel, hidden, customBuiltin, style } = entry;
    if (
      !style ||
      (builtinId !== undefined && !isBuiltinStyle(builtinId)) ||
      (iLevel !== undefined && !isStyleLevel(iLevel))
    )
      throw new RangeError('Invalid cell style');
    const { quotePrefix: _, cellStyle: __, ...format } = styleModel(decodeStyleModel(style));
    return {
      name: checkedStyleName(name),
      ...(builtinId !== undefined && { builtinId }),
      ...(iLevel !== undefined && { iLevel }),
      ...(hidden && { hidden: true }),
      ...(customBuiltin && { customBuiltin: true }),
      style: format,
    };
  };
  const names = new Set<string>();
  const styles: NamedCellStyle[] = [];
  let normal: NamedCellStyle | undefined;
  const isNormal = (entry: NamedCellStyle) => entry?.builtinId === 0;
  for (const entry of [...input.filter(isNormal), ...input.filter((item) => !isNormal(item))]) {
    const checked = drop ? optional(() => check(entry)) : check(entry);
    const key = checked?.name.toLowerCase();
    const first = checked?.builtinId === 0 || key === 'normal';
    if (!checked || !key || names.has(key) || (first && normal)) {
      if (drop) continue;
      throw new RangeError('Cell styles need different names');
    }
    names.add(key);
    if (!first) styles.push(checked);
    else {
      const { font: _, ...style } = checked.style;
      normal = { ...checked, builtinId: 0, style };
    }
  }
  const implied = check(ordinary);
  normal ??= implied;
  const same = !styles.length && JSON.stringify(normal) === JSON.stringify(implied);
  return same ? undefined : [normal, ...styles];
}

export function cellStyleXml(entry: Omit<NamedCellStyle, 'style'>, index: number): string {
  const { name, builtinId, iLevel, hidden, customBuiltin } = entry;
  return (
    `<cellStyle name="${escapeAttribute(name)}" xfId="${index}"` +
    (builtinId === undefined ? '' : ` builtinId="${builtinId}"`) +
    (iLevel === undefined ? '' : ` iLevel="${iLevel}"`) +
    (hidden ? ' hidden="1"' : '') +
    (customBuiltin ? ' customBuiltin="1"' : '') +
    '/>'
  );
}
