import { looseFlag, looseNumber } from './loose.js';
import { checkedVisual, type VisualRule } from './visual-rules.js';
import { Range } from './range.js';
import { copyStyle, type ConditionalStyle, type Style } from './style.js';
import { checkText, formulaText } from './value.js';
import { axisBounds, MAX_COLUMNS, MAX_ROWS } from './address.js';

export const MAX_RULE_PRIORITY = 2147483647;

const MAX_FORMULA_LENGTH = 8192;

const comparisons = [
  'equal',
  'notEqual',
  'greaterThan',
  'greaterThanOrEqual',
  'lessThan',
  'lessThanOrEqual',
  'between',
  'notBetween',
] as const;
export type CellIsOperators = (typeof comparisons)[number];
export const textConditions = [
  'containsText',
  'containsBlanks',
  'notContainsBlanks',
  'containsErrors',
  'notContainsErrors',
  'notContainsText',
  'beginsWith',
  'endsWith',
] as const;
export type ContainsTextOperators = (typeof textConditions)[number];
const periods = [
  'lastWeek',
  'thisWeek',
  'nextWeek',
  'yesterday',
  'today',
  'tomorrow',
  'last7Days',
  'lastMonth',
  'thisMonth',
  'nextMonth',
] as const;
export type TimePeriodTypes = (typeof periods)[number];

export interface ConditionalFormattingBaseRule {
  readonly priority?: number;
  readonly style?: ConditionalStyle;
  readonly stopIfTrue?: boolean;
}
type FormulaOperand = string | number | boolean;
interface FormulaCondition extends ConditionalFormattingBaseRule {
  readonly formulae?: readonly FormulaOperand[];
}
export interface ExpressionRuleType extends FormulaCondition {
  readonly type: 'expression';
}
export interface CellIsRuleType extends FormulaCondition {
  readonly type: 'cellIs';
  readonly operator?: CellIsOperators;
}
export interface Top10RuleType extends ConditionalFormattingBaseRule {
  readonly type: 'top10';
  readonly rank?: number;
  readonly percent?: boolean;
  readonly bottom?: boolean;
}
export interface AboveAverageRuleType extends ConditionalFormattingBaseRule {
  readonly type: 'aboveAverage';
  readonly aboveAverage?: boolean;
  /** Values equal to the average match too. */
  readonly equalAverage?: boolean;
  /** Match only values this many standard deviations from the average. */
  readonly stdDev?: number;
}
export interface DuplicateValuesRuleType extends ConditionalFormattingBaseRule {
  readonly type: 'duplicateValues' | 'uniqueValues';
}
export interface ContainsTextRuleType extends FormulaCondition {
  readonly type: 'containsText';
  readonly operator?: ContainsTextOperators;
  readonly text?: string;
}
export interface TimePeriodRuleType extends FormulaCondition {
  readonly type: 'timePeriod';
  readonly timePeriod?: TimePeriodTypes;
}
export type ConditionalFormattingRule =
  | ExpressionRuleType
  | CellIsRuleType
  | Top10RuleType
  | AboveAverageRuleType
  | DuplicateValuesRuleType
  | ContainsTextRuleType
  | TimePeriodRuleType
  | VisualRule;
export interface ConditionalFormattingOptions {
  readonly ref: string;
  readonly rules: readonly ConditionalFormattingRule[];
}

function checkedRule(
  source: ConditionalFormattingRule,
  snapshotStyle = copyStyle,
): ConditionalFormattingRule {
  // Read each live option once so the values checked are the ones serialized.
  const rule = { ...source };
  const { style } = rule;
  // Zero asks for the next free priority, as in ExcelJS. The file needs at least one.
  const priority = looseNumber(rule.priority) || undefined;
  const stopIfTrue = looseFlag(rule.stopIfTrue);
  if (
    priority !== undefined &&
    (!Number.isSafeInteger(priority) || priority < 1 || priority > MAX_RULE_PRIORITY)
  )
    throw new RangeError('Invalid conditional priority');
  if (stopIfTrue !== undefined && typeof stopIfTrue !== 'boolean')
    throw new TypeError('Invalid stop flag');
  const common = {
    ...(priority !== undefined && { priority }),
    ...(style && { style: snapshotStyle(style) }),
    ...(stopIfTrue !== undefined && { stopIfTrue }),
  };
  // A rule with one formula ignores any further ones, as in ExcelJS.
  const formulas = (count: number, extra = count === 1) => {
    const all = 'formulae' in rule ? rule.formulae : undefined;
    if (!Array.isArray(all) || (extra ? all.length < count : all.length !== count))
      throw new RangeError('Invalid conditional formula count');
    return Object.freeze(
      Array.from(all.slice(0, count), (value: FormulaOperand) => {
        if (typeof value === 'boolean') return value;
        if (typeof value === 'number' && Number.isFinite(value)) return value;
        if (
          typeof value !== 'string' ||
          !formulaText(value).trim() ||
          value.length > MAX_FORMULA_LENGTH
        )
          throw new RangeError('Invalid conditional formula');
        checkText(value);
        return value;
      }),
    );
  };
  const { type } = rule;
  switch (type) {
    case 'dataBar':
    case 'colorScale':
    case 'iconSet':
      return { ...common, ...checkedVisual(rule) };
    case 'expression':
      return { type, ...common, formulae: formulas(1) };
    case 'cellIs': {
      const operator = rule.operator ?? 'equal';
      if (!comparisons.includes(operator)) throw new RangeError('Invalid comparison');
      return {
        type,
        ...common,
        operator,
        formulae: formulas(operator === 'between' || operator === 'notBetween' ? 2 : 1, false),
      };
    }
    case 'aboveAverage': {
      const aboveAverage = looseFlag(rule.aboveAverage) ?? true;
      if (typeof aboveAverage !== 'boolean') throw new TypeError('Invalid aboveAverage flag');
      const equalAverage = looseFlag(rule.equalAverage);
      if (equalAverage !== undefined && typeof equalAverage !== 'boolean')
        throw new TypeError('Invalid equalAverage flag');
      const stdDev = looseNumber(rule.stdDev);
      if (stdDev !== undefined && (!Number.isInteger(stdDev) || stdDev < 0 || stdDev > 2147483647))
        throw new RangeError('Invalid standard deviation count');
      return {
        type,
        ...common,
        aboveAverage,
        ...(equalAverage !== undefined && { equalAverage }),
        ...(stdDev !== undefined && { stdDev }),
      };
    }
    case 'duplicateValues':
    case 'uniqueValues':
      return { type, ...common };
    case 'top10': {
      const rank = looseNumber(rule.rank) ?? 10;
      const percent = looseFlag(rule.percent) ?? false;
      const bottom = looseFlag(rule.bottom) ?? false;
      if (
        !Number.isSafeInteger(rank) ||
        rank < 1 ||
        rank > (percent ? 100 : 1000) ||
        typeof percent !== 'boolean' ||
        typeof bottom !== 'boolean'
      )
        throw new RangeError('Invalid top ten rule');
      return { type, ...common, rank, percent, bottom };
    }
    case 'containsText': {
      const { operator = 'containsText' } = rule;
      // ExcelJS searches for a number as for its digits.
      const text = Number.isFinite(rule.text) ? String(rule.text) : rule.text;
      if (!textConditions.includes(operator)) throw new RangeError('Invalid text criterion');
      if (text !== undefined) checkText(text);
      if (needsText(operator) && text === undefined && !rule.formulae)
        throw new RangeError('Missing conditional text');
      return {
        type,
        ...common,
        operator,
        ...(text !== undefined && { text }),
        ...(rule.formulae && { formulae: formulas(1) }),
      };
    }
    case 'timePeriod': {
      const { timePeriod } = rule;
      if (!timePeriod || !periods.includes(timePeriod))
        throw new RangeError('Invalid conditional time period');
      return { type, ...common, timePeriod, ...(rule.formulae && { formulae: formulas(1) }) };
    }
    default:
      throw new RangeError('Unknown conditional rule');
  }
}

/** The conditions that compare cells with a text. */
export function needsText(operator: ContainsTextOperators): boolean {
  return ['containsText', 'notContainsText', 'beginsWith', 'endsWith'].includes(operator);
}

export function textFormula(operator: ContainsTextOperators, text: string, anchor: string): string {
  const quoted = `"${text.replaceAll('"', '""')}"`;
  switch (operator) {
    case 'containsText':
      return `NOT(ISERROR(SEARCH(${quoted},${anchor})))`;
    case 'notContainsText':
      return `ISERROR(SEARCH(${quoted},${anchor}))`;
    case 'beginsWith':
      return `LEFT(${anchor},${text.length})=${quoted}`;
    case 'endsWith':
      return `RIGHT(${anchor},${text.length})=${quoted}`;
    case 'containsBlanks':
      return `LEN(TRIM(${anchor}))=0`;
    case 'notContainsBlanks':
      return `LEN(TRIM(${anchor}))>0`;
    case 'containsErrors':
      return `ISERROR(${anchor})`;
    case 'notContainsErrors':
      return `NOT(ISERROR(${anchor}))`;
  }
}

// ExcelJS keeps whole rows and columns as written. Excel saves their rectangle.
function area(item: string): string {
  const axis = axisBounds(item);
  if (!axis) return Range.parseCorners(item).shortRange;
  const { rows, start, end } = axis;
  return rows
    ? new Range(start, 1, end, MAX_COLUMNS).shortRange
    : new Range(1, start, MAX_ROWS, end).shortRange;
}

function checkedGroup(
  { ref, rules }: ConditionalFormattingOptions,
  capture: (rule: ConditionalFormattingRule) => ConditionalFormattingRule,
): ConditionalFormattingOptions {
  // A list of many areas can be longer than the text of a cell.
  if (typeof ref !== 'string') throw new TypeError('Expected a conditional formatting range');
  const ranges = ref.trim().split(/\s+/).map(area);
  if (!Array.isArray(rules) || !rules.length)
    throw new RangeError('Conditional formatting requires rules');
  // Shared rules can have different anchors in different groups. Check the
  // expanded search formula before writing priorities back to live rules.
  const anchor = ranges[0]!.split(':')[0]!;
  const checked = Array.from(rules, (source) => {
    const rule = capture(source);
    if (
      rule.type === 'containsText' &&
      needsText(rule.operator!) &&
      !rule.formulae &&
      textFormula(rule.operator!, rule.text!, anchor).length > MAX_FORMULA_LENGTH
    )
      throw new RangeError('Invalid conditional formula');
    return rule;
  });
  return Object.freeze({ ref: ranges.join(' '), rules: Object.freeze(checked) });
}

export function conditionalGroup(
  input: ConditionalFormattingOptions,
): ConditionalFormattingOptions {
  return checkedGroup(input, (rule) => Object.freeze(checkedRule(rule)));
}

export interface CapturedFormatting {
  readonly ref: string;
  // Captured styles hold the format code alone.
  readonly rules: readonly (ConditionalFormattingRule & {
    readonly priority: number;
    readonly style?: Style;
  })[];
}

// Capture every group before exposing priorities. The same caller-owned rule
// can occur in several groups and must receive just one generated priority.
export function captureConditionalFormatting(groups: readonly ConditionalFormattingOptions[]) {
  const captured = new Map<
    ConditionalFormattingRule,
    ConditionalFormattingRule & { priority?: number }
  >();
  const styles = new Map<ConditionalStyle, Style>();
  function snapshotStyle(style: ConditionalStyle) {
    const previous = styles.get(style);
    if (previous) return previous;
    const snapshot = copyStyle(style);
    styles.set(style, snapshot);
    return snapshot;
  }
  function capture(source: ConditionalFormattingRule) {
    const previous = captured.get(source);
    if (previous) return previous;
    const rule = checkedRule(source, snapshotStyle);
    captured.set(source, rule);
    return rule;
  }
  const snapshot = Array.from(groups, (group) => checkedGroup(group, capture));
  const next = automaticPriority(captured);
  for (const [source, rule] of captured) {
    if (rule.priority === undefined) {
      rule.priority = next();
      // Inputs may be frozen. They can still be written to the file.
      Reflect.set(source, 'priority', rule.priority);
    }
    Object.freeze(rule);
  }
  return Object.freeze(snapshot) as readonly CapturedFormatting[];
}

function automaticPriority(
  captured: ReadonlyMap<ConditionalFormattingRule, ConditionalFormattingRule>,
) {
  let next = 1;
  let missing = 0;
  for (const { priority } of captured.values()) {
    if (priority === undefined) missing++;
    else next = Math.max(next, priority + 1);
  }
  if (next + missing - 1 <= MAX_RULE_PRIORITY) return () => next++;

  // When explicit priorities reach the XML limit, use the available gaps in
  // sheet order. Keep every explicit value and the ordering of implicit rules.
  const used = new Set<number>();
  for (const { priority } of captured.values()) if (priority !== undefined) used.add(priority);
  next = 1;
  return () => {
    while (used.has(next)) next++;
    if (next > MAX_RULE_PRIORITY) throw new RangeError('No conditional priority available');
    return next++;
  };
}
