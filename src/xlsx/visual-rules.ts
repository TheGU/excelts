import type {
  CfvoTypes,
  Cvfo,
  DataBarRuleType,
  IconSetRuleType,
  IconSetTypes,
  VisualRule,
} from '../core/visual-rules.js';
import { barColorKeys, type BarColors } from '../core/visual-rules.js';
import { colorXml, readColor } from './color.js';
import { escapeText, escapeAttribute, decodeText } from './xml.js';
import { child, children, type XmlNode } from './reader/node.js';
import { invalid, type Budget } from './reader/budget.js';
import { storedFormula } from './functions.js';
import { formulaText } from '../core/value.js';

export const x14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
export const xm = 'http://schemas.microsoft.com/office/excel/2006/main';
const extensionUri = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}';
const linkUri = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
function cfvoText(value: string | number): string {
  return storedFormula(formulaText(String(value)));
}
function stopsXml(stops: readonly Cvfo[], extended = false): string {
  return stops
    .map(({ type, value }) => {
      if (extended)
        return value === undefined
          ? `<x14:cfvo type="${type}"/>`
          : `<x14:cfvo type="${type}"><xm:f>${escapeText(cfvoText(value))}</xm:f></x14:cfvo>`;
      const standard = type === 'autoMin' ? 'min' : type === 'autoMax' ? 'max' : type;
      return `<cfvo type="${standard}"${value === undefined ? '' : ` val="${escapeAttribute(cfvoText(value))}"`}/>`;
    })
    .join('');
}
function iconsXml(rule: IconSetRuleType, extended: boolean): string {
  const tag = extended ? 'x14:iconSet' : 'iconSet';
  const attrs = [
    `iconSet="${rule.iconSet}"`,
    rule.reverse && 'reverse="1"',
    !rule.showValue && 'showValue="0"',
    rule.custom && 'custom="1"',
  ].filter(Boolean);
  const icons =
    rule.icons
      ?.map(({ iconSet, iconId }) => `<x14:cfIcon iconSet="${iconSet}" iconId="${iconId}"/>`)
      .join('') ?? '';
  return `<${tag} ${attrs.join(' ')}>${stopsXml(rule.cfvo!, extended)}${icons}</${tag}>`;
}
function barXml(rule: DataBarRuleType, extended: boolean): string {
  const attrs = [
    `minLength="${rule.minLength}" maxLength="${rule.maxLength}" showValue="${Number(rule.showValue)}"`,
  ];
  if (!extended)
    return `<dataBar ${attrs[0]}>${stopsXml(rule.cfvo!)}${colorXml('color', rule.color!)}</dataBar>`;
  for (const key of [
    'border',
    'gradient',
    'negativeBarColorSameAsPositive',
    'negativeBarBorderColorSameAsPositive',
  ] as const)
    attrs.push(`${key}="${Number(rule[key])}"`);
  attrs.push(`axisPosition="${rule.axisPosition}" direction="${rule.direction}"`);
  let colors = '';
  for (const key of barColorKeys) {
    const color = rule[key] ?? (key === 'borderColor' && rule.border ? rule.color : undefined);
    if (color) colors += colorXml(`x14:${key}`, color);
  }
  return `<x14:dataBar ${attrs.join(' ')}>${stopsXml(rule.cfvo!, true)}${colors}</x14:dataBar>`;
}

/** Icons that only the extension block can hold. Its rules have no format index. */
export function extendedIcons(rule: { type: string; custom?: boolean; iconSet?: string }): boolean {
  return (
    rule.type === 'iconSet' &&
    (!!rule.custom || ['3Stars', '3Triangles', '5Boxes', 'NoIcons'].includes(rule.iconSet!))
  );
}

/** Collect extension records at the end of this worksheet, after the standard rules. */
export class VisualWriter {
  readonly #groups = new Map<string, string[]>();
  #serial = 0;
  constructor(private readonly sheetId: number) {}
  rule(rule: VisualRule, ref: string, attrs: string[], format: string): string {
    const wrap = (body: string) => `<cfRule ${attrs.join(' ')}>${body}</cfRule>`;
    if (rule.type === 'colorScale')
      return wrap(
        `<colorScale>${stopsXml(rule.cfvo!)}${rule.color!.map((c) => colorXml('color', c)).join('')}</colorScale>`,
      );
    if (rule.type === 'iconSet' && !extendedIcons(rule)) return wrap(iconsXml(rule, false));
    const id =
      `{${this.sheetId.toString(16).padStart(8, '0')}-0000-4000-8000-${(++this.#serial).toString(16).padStart(12, '0')}}`.toUpperCase();
    const group = this.#groups.get(ref) ?? [];
    this.#groups.set(ref, group);
    if (rule.type === 'iconSet') {
      group.push(
        `<x14:cfRule ${attrs.join(' ')} id="${id}">${iconsXml(rule, true)}${format}</x14:cfRule>`,
      );
      return '';
    }
    group.push(`<x14:cfRule type="dataBar" id="${id}">${barXml(rule, true)}</x14:cfRule>`);
    return wrap(
      barXml(rule, false) +
        `<extLst><ext uri="${linkUri}" xmlns:x14="${x14}"><x14:id>${id}</x14:id></ext></extLst>`,
    );
  }
  xml(): string {
    if (!this.#groups.size) return '';
    const groups = Array.from(
      this.#groups,
      ([ref, rules]) =>
        `<x14:conditionalFormatting>${rules.join('')}<xm:sqref>${ref}</xm:sqref></x14:conditionalFormatting>`,
    ).join('');
    return `<extLst><ext uri="${extensionUri}" xmlns:x14="${x14}" xmlns:xm="${xm}"><x14:conditionalFormattings>${groups}</x14:conditionalFormattings></ext></extLst>`;
  }
}

export function foreign(node: XmlNode, uri: string, name: string): XmlNode | undefined {
  return node.children.find((item) => item.name === name && item.uri === uri);
}
function readStops(node: XmlNode): Cvfo[] {
  return children(node, 'cfvo').map((stop) => {
    const type = stop.attrs.type as CfvoTypes;
    const raw = stop.attrs.val ?? foreign(stop, xm, 'f')?.text;
    if (raw === undefined) return { type };
    if (!raw.trim()) invalid();
    // A numeric kind may hold a reference or a defined name instead of a number.
    const number = type === 'formula' ? NaN : Number(raw);
    return { type, value: Number.isFinite(number) ? number : decodeText(raw) };
  });
}
function flag(text: string | undefined, fallback: boolean): boolean {
  if (text === undefined) return fallback;
  if (text === '1' || text === 'true') return true;
  if (text === '0' || text === 'false') return false;
  return invalid();
}
function readIcons(rule: XmlNode): IconSetRuleType {
  const node = child(rule, 'iconSet') ?? invalid();
  const { iconSet, reverse, showValue, custom } = node.attrs;
  const entries = children(node, 'cfIcon');
  if (entries.length > 5) invalid();
  const icons = entries.map(({ attrs }) => {
    if (node.uri !== x14 || !attrs.iconSet || !/^\d+$/.test(attrs.iconId ?? '')) invalid();
    return { iconSet: attrs.iconSet as IconSetTypes, iconId: Number(attrs.iconId) };
  });
  return {
    type: 'iconSet',
    ...(iconSet && { iconSet: iconSet as IconSetTypes }),
    cfvo: readStops(node),
    reverse: flag(reverse, false),
    showValue: flag(showValue, true),
    custom: flag(custom, icons.length > 0),
    ...(icons.length && { icons }),
  };
}

/** The extension record that a standard rule names as its own detail. */
export function linkedId(rule: XmlNode): string | undefined {
  const list = child(rule, 'extLst');
  const link = list && children(list, 'ext').find((item) => item.attrs.uri === linkUri);
  return link && foreign(link, x14, 'id')?.text;
}

/** Link each standard bar with at most one matching extension on the same sheet and range. */
export class VisualReader {
  readonly #bars = new Map<string, { ref: string; node: XmlNode }>();
  /** Extension records that are rules of their own, by their range. */
  readonly rules = new Map<string, XmlNode[]>();
  constructor(extList: XmlNode | undefined, budget: Budget) {
    if (!extList || budget.ignores('conditionalFormatting')) return;
    for (const ext of children(extList, 'ext')) {
      const formats = foreign(ext, x14, 'conditionalFormattings');
      if (ext.attrs.uri !== extensionUri || !formats) continue;
      for (const group of children(formats, 'conditionalFormatting')) {
        const ref = foreign(group, xm, 'sqref')?.text.trim() ?? '';
        budget.take('maxConditionalRanges', ref.split(/\s+/).length);
        for (const rule of children(group, 'cfRule')) {
          const { id, type } = rule.attrs;
          const node = child(rule, 'dataBar');
          // The detail of a standard bar has no priority of its own.
          if (type === 'dataBar' && id && node) this.#bars.set(id, { ref, node });
          if (type === 'iconSet' || rule.attrs.priority !== undefined) {
            const list = this.rules.get(ref) ?? [];
            list.push(rule);
            this.rules.set(ref, list);
          }
        }
      }
    }
  }
  read(rule: XmlNode, ref: string): VisualRule {
    if (rule.attrs.type === 'iconSet') return readIcons(rule);
    if (rule.attrs.type === 'colorScale') {
      const node = child(rule, 'colorScale') ?? invalid();
      return {
        type: 'colorScale',
        cfvo: readStops(node),
        color: children(node, 'color').map((c) => readColor(c) ?? invalid()),
      };
    }
    const basic = child(rule, 'dataBar') ?? invalid();
    // A bar of the extension block holds its detail itself.
    const own = rule.uri === x14;
    const color = readColor(child(basic, own ? 'fillColor' : 'color'));
    // ExcelJS can emit an empty identifier without writing any x14 detail.
    const id = linkedId(rule);
    const record = this.#bars.get(id ?? '');
    const detail = own ? basic : record?.ref === ref ? record.node : undefined;
    if (record && detail === record.node) this.#bars.delete(id!);
    const attrs = { ...basic.attrs, ...detail?.attrs };
    const colors: BarColors = {};
    if (detail) {
      for (const key of barColorKeys) {
        const value = readColor(child(detail, key));
        if (value) colors[key] = value;
      }
    }
    const stops = detail ? readStops(detail) : [];
    return {
      type: 'dataBar',
      cfvo: stops.length ? stops : readStops(basic),
      ...(color && { color }),
      ...colors,
      // The defaults of the file format differ from those of a new rule.
      minLength: Number(attrs.minLength ?? 10),
      maxLength: Number(attrs.maxLength ?? 90),
      showValue: flag(attrs.showValue, true),
      gradient: flag(attrs.gradient, true),
      border: flag(attrs.border, false),
      negativeBarColorSameAsPositive: flag(attrs.negativeBarColorSameAsPositive, true),
      negativeBarBorderColorSameAsPositive: flag(attrs.negativeBarBorderColorSameAsPositive, true),
      axisPosition: (attrs.axisPosition ?? 'auto') as NonNullable<DataBarRuleType['axisPosition']>,
      direction: (attrs.direction ?? 'context') as NonNullable<DataBarRuleType['direction']>,
    };
  }
}
