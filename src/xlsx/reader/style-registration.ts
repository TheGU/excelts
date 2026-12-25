import { copyStyle, type CellStyle } from '../../core/style.js';
import { differentialXml } from '../differential.js';
import { builtinFormatId } from '../number-formats.js';
import { escapeAttribute, spreadsheet } from '../xml.js';
import { child, type XmlNode } from './node.js';
import { normalizeLines, styleSection } from './xml.js';

// Only nonempty, validated sections are extended. Retain their offsets, not
// the parsed tree. Preserve unknown attributes and namespace declarations.
function section(root: XmlNode, name: string, count: number) {
  const node = child(root, name);
  const span = node && count ? styleSection(node) : undefined;
  if (!span) return;
  const records: string[] = [];
  return {
    ...span,
    records,
    append(xml: string) {
      const open = xml.slice(span.start, span.openEnd - 1);
      let found = false;
      const size = count + records.length;
      // Skip complete quoted values so text like ' count="4"' is untouched.
      const updated = open.replace(
        /"[^"]*"|'[^']*'|\scount\s*=\s*(?:"[^"]*"|'[^']*')/g,
        (token) => {
          if (token.startsWith('"') || token.startsWith("'")) return token;
          found = true;
          return ' count="' + size + '"';
        },
      );
      const close = xml.lastIndexOf('</', span.end - 1);
      return (
        updated +
        (found ? '' : ' count="' + size + '"') +
        '>' +
        xml.slice(span.openEnd, close) +
        records.join('') +
        xml.slice(close, span.end)
      );
    },
  };
}

// A cached reader can append differentials only to existing tables. The
// original XML remains the source for every render, including after reuse.
export function cachedRegistration(
  root: XmlNode,
  bytes: Uint8Array | undefined,
  formats: Map<number, string>,
  count: number,
) {
  const dxfs = section(root, 'dxfs', count);
  const numbers = section(root, 'numFmts', formats.size);
  const sections = [dxfs, numbers]
    .filter((section) => section !== undefined)
    .sort((a, b) => b.start - a.start);
  const added = new Map<string, number>();
  const models: (CellStyle & { readonly numFmtId?: number })[] = [];
  let next = 164 + formats.size;
  let source: string | undefined;
  const namespace = ' xmlns="' + spreadsheet + '"';
  return {
    get(id: number) {
      return models[id - count];
    },
    add(input: CellStyle) {
      if (!dxfs) throw new TypeError('No cached differential style table');
      const style = copyStyle(input);
      const code = style.numFmt;
      const known = code ? (builtinFormatId(code) ?? added.get(code)) : 0;
      if (known === undefined && !numbers)
        throw new TypeError('No cached custom number format table');
      while (formats.has(next)) next++;
      const id = known ?? next;
      const record = differentialXml(style, id).replace('<dxf>', '<dxf' + namespace + '>');
      if (code && known === undefined && numbers) {
        numbers.records.push(
          `<numFmt${namespace} numFmtId="${id}" formatCode="${escapeAttribute(code)}"/>`,
        );
        added.set(code, id);
        next++;
      }
      dxfs.records.push(record);
      models.push(Object.freeze({ ...style, ...(code && { numFmtId: id }) }));
      return count + models.length - 1;
    },
    xml() {
      if (source === undefined) {
        source = normalizeLines(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
        bytes = undefined;
      }
      // Apply the rightmost edit first to keep both original offsets valid.
      let xml = source;
      for (const item of sections)
        if (item.records.length)
          xml = xml.slice(0, item.start) + item.append(xml) + xml.slice(item.end);
      return xml;
    },
  };
}
