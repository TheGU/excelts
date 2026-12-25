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

export const x14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const xm = 'http://schemas.microsoft.com/office/excel/2006/main';
const extensionUri = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}';
const linkUri = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
function stopsXml(stops: readonly Cvfo[], extended = false): string {
  return stops
    .map(({ type, value }) => {
      if (extended)
        return value === undefined
          ? `<x14:cfvo type="${type}"/>`
          : `<x14:cfvo type="${type}"><xm:f>${escapeText(String(value))}</xm:f></x14:cfvo>`;
      const standard = type === 'autoMin' ? 'min' : type === 'autoMax' ? 'max' : type;
      return `<cfvo type="${standard}"${value === undefined ? '' : ` val="${escapeAttribute(String(value))}"`}/>`;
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

/** Collect extension records at the end of this worksheet, after the standard rules. */
export class VisualWriter {
  readonly #groups = new Map<string, string[]>();
  #serial = 0;
  constructor(private readonly sheetId: number) {}
  rule(rule: VisualRule, ref: string, attrs: string[]): string {
    const wrap = (body: string) => `<cfRule ${attrs.join(' ')}>${body}</cfRule>`;
    if (rule.type === 'colorScale')
      return wrap(
        `<colorScale>${stopsXml(rule.cfvo!)}${rule.color!.map((c) => colorXml('color', c)).join('')}</colorScale>`,
      );
    if (
      rule.type === 'iconSet' &&
      !rule.custom &&
      !['3Stars', '3Triangles', '5Boxes', 'NoIcons'].includes(rule.iconSet!)
    )
      return wrap(iconsXml(rule, false));
    const id =
      `{${this.sheetId.toString(16).padStart(8, '0')}-0000-4000-8000-${(++this.#serial).toString(16).padStart(12, '0')}}`.toUpperCase();
    const group = this.#groups.get(ref) ?? [];
    this.#groups.set(ref, group);
    if (rule.type === 'iconSet') {
      group.push(`<x14:cfRule ${attrs.join(' ')} id="${id}">${iconsXml(rule, true)}</x14:cfRule>`);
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

function foreign(node: XmlNode, uri: string, name: string): XmlNode | undefined {
  return node.children.find((item) => item.name === name && item.uri === uri);
}
function readStops(node: XmlNode): Cvfo[] {
  return children(node, 'cfvo').map((stop) => {
    const type = stop.attrs.type as CfvoTypes;
    const raw = stop.attrs.val ?? foreign(stop, xm, 'f')?.text;
    if (raw === undefined) return { type };
    if (!raw.trim()) invalid();
    // A numeric kind may hold a reference such as $A$12. Other words stay invalid.
    const formula = type === 'formula' || /^\s*=?[$]?[A-Za-z]{1,3}[$]?\d|[!(]/.test(raw);
    return { type, value: formula ? decodeText(raw) : Number(raw) };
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

// Distinguish an absent extension from ExcelJS's empty <x14:id/> marker.
function barLink(rule: XmlNode): string | undefined {
  const lists = children(rule, 'extLst');
  if (!lists.length) return undefined;
  const list = lists[0]!;
  const link = child(list, 'ext') ?? invalid();
  const marker = foreign(link, x14, 'id') ?? invalid();
  if (
    lists.length !== 1 ||
    list.children.length !== 1 ||
    link.attrs.uri !== linkUri ||
    link.children.length !== 1 ||
    marker.children.length ||
    (!marker.text && Object.keys(marker.attrs).length)
  )
    invalid();
  return marker.text;
}

/** Link each standard bar with at most one matching extension on the same sheet and range. */
export class VisualReader {
  readonly #bars = new Map<string, { ref: string; node: XmlNode }>();
  readonly icons = new Map<string, XmlNode[]>();
  constructor(extList: XmlNode | undefined, budget: Budget) {
    if (!extList) return;
    const ids = new Set<string>();
    const entries = children(extList, 'ext');
    if (!entries.length || entries.length !== extList.children.length) invalid('UNSUPPORTED');
    for (const ext of entries) {
      if (ext.attrs.uri !== extensionUri) invalid('UNSUPPORTED');
      if (budget.ignores('conditionalFormatting')) continue;
      const formats = foreign(ext, x14, 'conditionalFormattings') ?? invalid();
      for (const group of children(formats, 'conditionalFormatting')) {
        const ref = foreign(group, xm, 'sqref')?.text.trim() ?? invalid();
        budget.take('maxConditionalRanges', ref.split(/\s+/).length);
        for (const rule of children(group, 'cfRule')) {
          const id = rule.attrs.id ?? invalid();
          if (!/^\{[0-9A-F]{8}-(?:[0-9A-F]{4}-){3}[0-9A-F]{12}\}$/i.test(id)) invalid();
          if (ids.has(id)) invalid();
          ids.add(id);
          if (rule.attrs.type === 'dataBar') {
            this.#bars.set(id, { ref, node: child(rule, 'dataBar') ?? invalid() });
          } else if (rule.attrs.type === 'iconSet') {
            const list = this.icons.get(ref) ?? [];
            list.push(rule);
            this.icons.set(ref, list);
          } else invalid('UNSUPPORTED');
        }
      }
    }
  }
  finish(): void {
    if (this.#bars.size) invalid();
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
    const color = readColor(child(basic, 'color'));
    const id = barLink(rule);
    let detail: XmlNode | undefined;
    if (id === '') {
      // ExcelJS can emit a placeholder without writing any x14 detail.
      // Require a complete standard bar and leave real extensions for finish().
      if (
        rule.children.length !== 2 ||
        basic.children.length !== 3 ||
        children(basic, 'cfvo').length !== 2 ||
        !color
      )
        invalid();
    } else if (id !== undefined) {
      const record = this.#bars.get(id);
      if (!record || record.ref !== ref) invalid();
      detail = record.node;
      this.#bars.delete(id);
    }
    const attrs = { ...basic.attrs, ...detail?.attrs };
    const colors: BarColors = {};
    if (detail) {
      for (const key of barColorKeys) {
        const entries = children(detail, key);
        if (entries.length > 1) invalid();
        if (entries.length) colors[key] = readColor(entries[0]) ?? invalid();
      }
    }
    const stops = detail ? readStops(detail) : [];
    return {
      type: 'dataBar',
      cfvo: stops.length ? stops : readStops(basic),
      ...(color && { color }),
      ...colors,
      minLength: Number(attrs.minLength ?? 0),
      maxLength: Number(attrs.maxLength ?? 100),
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
