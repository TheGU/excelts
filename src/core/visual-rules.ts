import { looseFlag } from './loose.js';
import type { ConditionalFormattingBaseRule } from './conditional-formatting.js';
import { copyColor, type Color } from './style.js';
import { checkText, formulaText } from './value.js';

const icons = [
  '5Arrows',
  '5ArrowsGray',
  '5Boxes',
  '5Quarters',
  '5Rating',
  '4Arrows',
  '4ArrowsGray',
  '4Rating',
  '4RedToBlack',
  '4TrafficLights',
  'NoIcons',
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3Signs',
  '3Stars',
  '3Symbols',
  '3Symbols2',
  '3TrafficLights1',
  '3TrafficLights2',
  '3Triangles',
] as const;
export type IconSetTypes = (typeof icons)[number];
export type CfvoTypes =
  'percentile' | 'percent' | 'num' | 'formula' | 'min' | 'max' | 'autoMin' | 'autoMax';
export interface Cvfo {
  readonly type: CfvoTypes;
  readonly value?: number | string;
}
interface VisualBase extends ConditionalFormattingBaseRule {
  readonly cfvo?: readonly Cvfo[];
}
export interface ColorScaleRuleType extends VisualBase {
  readonly type: 'colorScale';
  readonly color?: readonly Color[];
}
export interface IconSetRuleType extends VisualBase {
  readonly type: 'iconSet';
  /** ExcelJS also accepts its README spelling for the default traffic lights. */
  readonly iconSet?: IconSetTypes | '3TrafficLights';
  readonly showValue?: boolean;
  readonly reverse?: boolean;
  readonly custom?: boolean;
  readonly icons?: readonly { readonly iconSet: IconSetTypes; readonly iconId?: number }[];
}
export const barColorKeys = [
  'borderColor',
  'negativeFillColor',
  'negativeBorderColor',
  'axisColor',
] as const;
export type BarColors = Partial<Record<(typeof barColorKeys)[number], Color>>;

export interface DataBarRuleType extends VisualBase, Readonly<BarColors> {
  readonly type: 'dataBar';
  readonly color?: Color;
  readonly gradient?: boolean;
  readonly minLength?: number;
  readonly maxLength?: number;
  readonly showValue?: boolean;
  readonly border?: boolean;
  readonly negativeBarColorSameAsPositive?: boolean;
  readonly negativeBarBorderColorSameAsPositive?: boolean;
  readonly axisPosition?: 'auto' | 'middle' | 'none';
  readonly direction?: 'context' | 'leftToRight' | 'rightToLeft';
}
export type VisualRule = ColorScaleRuleType | IconSetRuleType | DataBarRuleType;

function threshold({ type, value }: Cvfo): Cvfo {
  switch (type) {
    case 'min':
    case 'max':
    case 'autoMin':
    case 'autoMax':
      return Object.freeze({ type });
    case 'formula':
      if (typeof value !== 'string' && !Number.isFinite(value))
        throw new RangeError('Invalid threshold formula');
      checkText(String(value));
      if (!formulaText(String(value)).trim() || String(value).length > 8192)
        throw new RangeError('Invalid threshold formula');
      return Object.freeze({ type, value: String(value) });
    case 'num':
    case 'percent':
    case 'percentile':
      // Excel also accepts a cell formula as the bound.
      if (typeof value === 'string' && value.trim() && value.length <= 8192) {
        checkText(value);
        return Object.freeze({ type, value });
      }
      if (
        typeof value !== 'number' ||
        !Number.isFinite(value) ||
        (type !== 'num' && (value < 0 || value > 100))
      )
        throw new RangeError('Invalid threshold');
      return Object.freeze({ type, value });
    default:
      throw new RangeError('Unknown threshold');
  }
}
function thresholds(stops: readonly Cvfo[] | undefined, count: number): readonly Cvfo[] {
  if (!Array.isArray(stops) || count < 2 || count > 5 || stops.length !== count)
    throw new RangeError('Invalid threshold count');
  return Object.freeze(Array.from(stops, threshold));
}
function bool(input: boolean | undefined, fallback: boolean): boolean {
  const value = looseFlag(input);
  if (value === undefined) return fallback;
  if (typeof value !== 'boolean') throw new TypeError('Invalid visual rule flag');
  return value;
}
function iconMappings(entries: NonNullable<IconSetRuleType['icons']>, count: number) {
  if (!Array.isArray(entries) || entries.length !== count)
    throw new RangeError('Expected one icon per threshold');
  return Object.freeze(
    Array.from(entries, (entry: (typeof entries)[number], position) => {
      const { iconSet, iconId = position } = entry;
      if (!icons.includes(iconSet)) throw new RangeError('Unknown custom icon set');
      const limit = iconSet === 'NoIcons' ? 5 : Number(iconSet[0]);
      if (!Number.isInteger(iconId) || iconId < 0 || iconId >= limit)
        throw new RangeError('Invalid custom icon index');
      return Object.freeze({ iconSet, iconId });
    }),
  );
}
export function checkedVisual(rule: VisualRule): VisualRule {
  const { type } = rule;
  if (type === 'colorScale') {
    if (!Array.isArray(rule.color)) throw new RangeError('Missing scale colors');
    const cfvo = thresholds(rule.cfvo, rule.color.length);
    return { type, cfvo, color: Object.freeze(Array.from(rule.color, copyColor)) };
  }
  const showValue = bool(rule.showValue, true);
  if (type === 'iconSet') {
    const { iconSet: family = '3TrafficLights1' } = rule;
    const iconSet = family === '3TrafficLights' ? '3TrafficLights1' : family;
    if (!icons.includes(iconSet)) throw new RangeError('Unknown icon set');
    const count = iconSet === 'NoIcons' ? 3 : Number(iconSet[0]);
    const custom = bool(rule.custom, rule.icons !== undefined);
    if (!custom && rule.icons !== undefined) throw new RangeError('Custom icons disabled');
    const stops =
      rule.cfvo ??
      Array.from({ length: count }, (_, i) => ({
        type: 'percent' as const,
        value: Math.floor((i * 100) / count),
      }));
    return {
      type,
      iconSet,
      showValue,
      reverse: bool(rule.reverse, false),
      custom,
      ...(rule.icons !== undefined && { icons: iconMappings(rule.icons, count) }),
      cfvo: thresholds(stops, count),
    };
  }
  const { minLength = 0, maxLength = 100, axisPosition = 'auto', direction = 'context' } = rule;
  if (
    !Number.isInteger(minLength) ||
    !Number.isInteger(maxLength) ||
    minLength < 0 ||
    minLength > maxLength ||
    maxLength > 100
  )
    throw new RangeError('Invalid bar length');
  if (
    !['auto', 'middle', 'none'].includes(axisPosition) ||
    !['context', 'leftToRight', 'rightToLeft'].includes(direction)
  )
    throw new RangeError('Invalid bar layout');
  const colors: BarColors = {};
  for (const key of barColorKeys) {
    const color = rule[key];
    if (color !== undefined) colors[key] = copyColor(color);
  }
  return {
    type,
    showValue,
    minLength,
    maxLength,
    axisPosition,
    direction,
    color: copyColor(rule.color ?? { argb: 'FF638EC6' }),
    ...colors,
    cfvo: thresholds(rule.cfvo ?? [{ type: 'min' }, { type: 'max' }], 2),
    gradient: bool(rule.gradient, true),
    border: bool(rule.border, false),
    negativeBarColorSameAsPositive: bool(rule.negativeBarColorSameAsPositive, true),
    negativeBarBorderColorSameAsPositive: bool(rule.negativeBarBorderColorSameAsPositive, true),
  };
}
