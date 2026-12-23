import { columnLabel, checkRow, parseAddress, MAX_ROWS, MAX_COLUMNS } from '../core/address.js';
import type { Cell } from '../core/cell.js';
import type { Comment } from '../core/note.js';
import type { Worksheet } from '../core/worksheet.js';
import { checkText } from '../core/value.js';
import { runXml } from './shared-strings.js';
import { declaration, spreadsheet, escapeText, decodeText } from './xml.js';
import { readString } from './reader/values.js';
import { invalid } from './reader/budget.js';
import { child, children, type XmlNode } from './reader/node.js';

const defaultInset = [0.13, 0.13, 0.25, 0.25] as const;
const vml = 'urn:schemas-microsoft-com:vml';
const office = 'urn:schemas-microsoft-com:office:office';
const excel = 'urn:schemas-microsoft-com:office:excel';

export type NoteCell = Pick<Cell, 'col' | 'row' | 'address' | 'noteSnapshot' | 'noteAuthor'>;
function defaultAnchor(row: number, col: number, clamp = true): string {
  const left = clamp ? Math.min(col, MAX_COLUMNS - 3) : col;
  const above = Math.max(0, row - 2);
  const top = clamp ? Math.min(above, MAX_ROWS - 5) : above;
  return `${left}, 6, ${top}, 14, ${left + 2}, 2, ${top + 4}, 16`;
}

function noteShape(cell: NoteCell, id: number, note: NoteCell['noteSnapshot']): string {
  const { margins, protection, anchor, editAs = 'absolute' } = typeof note === 'object' ? note : {};
  const inset = (margins?.inset ?? defaultInset)
    .map((n) => Number((n * 10).toFixed(8)) + 'mm')
    .join(',');
  return [
    `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;width:108pt;height:60pt;visibility:hidden" fillcolor="#ffffe1" o:insetmode="${margins?.insetmode ?? 'auto'}">`,
    `<v:textbox inset="${inset}"><div style="text-align:left"/></v:textbox>`,
    '<x:ClientData ObjectType="Note">',
    editAs === 'absolute' ? '<x:MoveWithCells/>' : '',
    editAs !== 'twoCells' ? '<x:SizeWithCells/>' : '',
    `<x:Anchor>${anchor ?? defaultAnchor(cell.row, cell.col)}</x:Anchor>`,
    `<x:Locked>${protection?.locked ?? 'True'}</x:Locked><x:AutoFill>False</x:AutoFill><x:LockText>${protection?.lockText ?? 'True'}</x:LockText>`,
    `<x:Row>${cell.row - 1}</x:Row><x:Column>${cell.col - 1}</x:Column>`,
    '</x:ClientData></v:shape>',
  ].join('');
}

function* allocated(sheet: Worksheet) {
  for (const row of sheet.allocatedRows()) yield* row.allocatedCells();
}
export function noteParts(
  sheet: Worksheet,
  cells: Iterable<NoteCell> = allocated(sheet),
): { comments: string; drawing: string } | undefined {
  const authors = new Map<string, number>();
  const notes: string[] = [],
    shapes: string[] = [];
  for (const cell of cells) {
    const note = cell.noteSnapshot;
    if (note === undefined) continue;
    const author = cell.noteAuthor;
    if (!authors.has(author)) authors.set(author, authors.size);
    const runs = typeof note === 'string' ? [{ text: note }] : note.texts!;
    notes.push(
      `<comment ref="${cell.address}" authorId="${authors.get(author)}"><text>${runs.map(runXml).join('')}</text></comment>`,
    );
    shapes.push(noteShape(cell, 1025 + shapes.length, note));
  }
  if (!notes.length) return undefined;
  const names = Array.from(authors.keys(), (name) => `<author>${escapeText(name)}</author>`).join(
    '',
  );
  return {
    comments: `${declaration}<comments xmlns="${spreadsheet}"><authors>${names}</authors><commentList>${notes.join('')}</commentList></comments>`,
    drawing: `<xml xmlns:v="${vml}" xmlns:o="${office}" xmlns:x="${excel}"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes.join('')}</xml>`,
  };
}

function point(text: string | undefined): number {
  if (!text || !/^\d+$/.test(text)) invalid();
  return Number(text) + 1;
}
function flag(text: string | undefined): 'True' | 'False' {
  if (text === undefined || text === 'True' || text === '1') return 'True';
  if (text === 'False' || text === '0') return 'False';
  return invalid();
}
function margin(text: string): number {
  const match = /^(\d+(?:\.\d+)?)(mm|cm|pt|in)?$/.exec(text.trim()) ?? invalid();
  const factor =
    match[2] === 'cm' ? 1 : match[2] === 'in' ? 2.54 : match[2] === 'pt' ? 2.54 / 72 : 0.1;
  return Number((Number(match[1]) * factor).toFixed(10));
}
function shapes(root: XmlNode): Map<string, Comment> {
  const result = new Map<string, Comment>();
  for (const shape of root.children) {
    if (shape.uri !== vml || shape.name !== 'shape') continue;
    const data = shape.children.find((n) => n.uri === excel && n.name === 'ClientData');
    if (!data || data.attrs.ObjectType !== 'Note') invalid('UNSUPPORTED');
    const row = point(child(data, 'Row')?.text),
      col = point(child(data, 'Column')?.text);
    checkRow(row);
    const address = columnLabel(col) + row;
    if (result.has(address)) invalid();
    const box = child(shape, 'textbox');
    const inset = box?.attrs.inset?.split(',', 5).map(margin) ?? [...defaultInset];
    if (inset.length !== defaultInset.length) invalid();
    const insetmode = shape.attrs['o:insetmode'] ?? 'auto';
    if (insetmode !== 'auto' && insetmode !== 'custom') invalid();
    const anchors = children(data, 'Anchor');
    if (anchors.length > 1 || anchors[0]?.children.length) invalid();
    // Recognize both generators before validating explicit rectangles.
    // ExcelJS can place the generated box beyond the last row or column.
    const anchor = anchors[0]?.text
      .split(',', 9)
      .map((field) => field.trim())
      .join(', ');
    result.set(address, {
      ...(anchor !== undefined &&
        anchor !== defaultAnchor(row, col) &&
        anchor !== defaultAnchor(row, col, false) && { anchor }),
      margins: { insetmode, inset },
      protection: {
        locked: flag(child(data, 'Locked')?.text),
        lockText: flag(child(data, 'LockText')?.text),
      },
      editAs: child(data, 'MoveWithCells')
        ? 'absolute'
        : child(data, 'SizeWithCells')
          ? 'oneCells'
          : 'twoCells',
    });
  }
  return result;
}

function noteRuns(node: XmlNode) {
  // An empty comment keeps its settings and an editable list of runs.
  if (!node.children.length && !node.text.trim()) return [];
  const content = readString(node);
  return typeof content === 'string' ? [{ text: content }] : content.richText;
}

export function readNotes(sheet: Worksheet, comments: XmlNode, drawing?: XmlNode): void {
  const positions = drawing ? shapes(drawing) : new Map<string, Comment>();
  const authors = children(child(comments, 'authors') ?? invalid(), 'author').map((node) =>
    decodeText(node.text),
  );
  for (const author of authors) checkText(author);
  const list = child(comments, 'commentList') ?? invalid();
  for (const item of list.children) {
    if (item.uri !== comments.uri || item.name !== 'comment') invalid();
    const { row, col } = parseAddress(item.attrs.ref ?? invalid());
    const cell = sheet.getCell(row, col);
    if (cell.noteSnapshot !== undefined) invalid();
    const author = authors[point(item.attrs.authorId) - 1] ?? invalid();
    const texts = noteRuns(child(item, 'text') ?? invalid());
    const settings = positions.get(cell.address);
    positions.delete(cell.address);
    const plain =
      texts.length === 1 &&
      !texts[0]!.font &&
      (!settings ||
        (settings.anchor === undefined &&
          settings.editAs === 'absolute' &&
          settings.margins?.insetmode === 'auto' &&
          settings.margins.inset?.every((value, i) => value === defaultInset[i]) &&
          settings.protection?.locked === 'True' &&
          settings.protection.lockText === 'True'));
    cell.attachNote(plain ? texts[0]!.text : { texts, ...settings }, author);
  }
  if (positions.size) invalid();
}
