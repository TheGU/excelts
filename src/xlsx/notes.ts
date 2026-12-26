import { columnLabel, checkRow, parseAddress, MAX_ROWS, MAX_COLUMNS } from '../core/address.js';
import type { Cell } from '../core/cell.js';
import { copyNote, type Comment } from '../core/note.js';
import type { RichText } from '../core/value.js';
import { fitAnchor } from './note-size.js';
import { sheetBoxes } from '../core/anchor.js';
import type { Worksheet } from '../core/worksheet.js';
import { runXml } from './shared-strings.js';
import { declaration, spreadsheet, escapeText, decodeText } from './xml.js';
import { readString } from './reader/values.js';
import { invalid, optional } from './reader/budget.js';
import { child, children, type XmlNode } from './reader/node.js';

const defaultInset = [0.13, 0.13, 0.25, 0.25] as const;
const vml = 'urn:schemas-microsoft-com:vml';
const office = 'urn:schemas-microsoft-com:office:office';
const excel = 'urn:schemas-microsoft-com:office:excel';

export type NoteCell = Pick<Cell, 'col' | 'row' | 'address' | 'noteSnapshot' | 'noteAuthor'>;
// The column and row where a generated box starts.
function boxStart(row: number, col: number, clamp = true) {
  const above = Math.max(0, row - 2);
  return clamp
    ? { left: Math.min(col, MAX_COLUMNS - 3), top: Math.min(above, MAX_ROWS - 5) }
    : { left: col, top: above };
}
function defaultAnchor(row: number, col: number, clamp = true): string {
  const { left, top } = boxStart(row, col, clamp);
  return `${left}, 6, ${top}, 14, ${left + 2}, 2, ${top + 4}, 16`;
}

// A fitted box starts at the same corner as the default one.
function textAnchor(
  boxes: ReturnType<typeof sheetBoxes>,
  row: number,
  col: number,
  runs: readonly RichText[],
  inset: readonly number[] = defaultInset,
): string {
  const { left, top } = boxStart(row, col);
  return fitAnchor(boxes, left, top, runs, inset);
}

function noteShape(
  boxes: ReturnType<typeof sheetBoxes>,
  cell: NoteCell,
  id: number,
  note: NoteCell['noteSnapshot'],
): string {
  const {
    texts,
    margins,
    protection,
    anchor,
    autoSize,
    editAs = 'absolute',
  } = typeof note === 'object' ? note : {};
  const box =
    anchor ??
    (autoSize
      ? textAnchor(boxes, cell.row, cell.col, texts!, margins?.inset)
      : defaultAnchor(cell.row, cell.col));
  const fit = autoSize ? ' style="mso-fit-shape-to-text:t"' : '';
  const inset = (margins?.inset ?? defaultInset)
    .map((n) => Number((n * 10).toFixed(8)) + 'mm')
    .join(',');
  return [
    `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;width:108pt;height:60pt;visibility:hidden" fillcolor="#ffffe1" o:insetmode="${margins?.insetmode ?? 'auto'}">`,
    `<v:textbox${fit} inset="${inset}"><div style="text-align:left"/></v:textbox>`,
    '<x:ClientData ObjectType="Note">',
    editAs === 'absolute' ? '<x:MoveWithCells/>' : '',
    editAs !== 'twoCells' ? '<x:SizeWithCells/>' : '',
    `<x:Anchor>${box}</x:Anchor>`,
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
  block = 1,
): { comments: string; drawing: string; blocks: number } | undefined {
  const boxes = sheetBoxes(sheet);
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
    shapes.push(noteShape(boxes, cell, block * 1024 + 1 + shapes.length, note));
  }
  if (!notes.length) return undefined;
  // Excel needs distinct shape ids across sheets. Each idmap entry claims a
  // block of 1024 ids, and a large sheet claims the following blocks too.
  const blocks = 1 + Math.floor(shapes.length / 1024);
  const claimed = Array.from({ length: blocks }, (_, i) => block + i).join(',');
  const names = Array.from(authors.keys(), (name) => `<author>${escapeText(name)}</author>`).join(
    '',
  );
  return {
    blocks,
    comments: `${declaration}<comments xmlns="${spreadsheet}"><authors>${names}</authors><commentList>${notes.join('')}</commentList></comments>`,
    drawing: `<xml xmlns:v="${vml}" xmlns:o="${office}" xmlns:x="${excel}"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${claimed}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes.join('')}</xml>`,
  };
}

function point(text: string | undefined): number {
  if (!text || !/^\d+$/.test(text)) invalid();
  return Number(text) + 1;
}
function flag(text: string | undefined): 'True' | 'False' {
  return text === 'False' || text === '0' ? 'False' : 'True';
}
function margin(text: string, side: number): number {
  const match = /^(\d+(?:\.\d+)?)(mm|cm|pt|in)?$/.exec(text.trim());
  if (!match) return defaultInset[side]!;
  const factor =
    match[2] === 'cm' ? 1 : match[2] === 'in' ? 2.54 : match[2] === 'pt' ? 2.54 / 72 : 0.1;
  return Number((Number(match[1]) * factor).toFixed(10));
}

// A VML style is a list of declarations, as in CSS.
function fitsText(style: string | undefined): boolean {
  return !!style?.split(';').some((declaration) => {
    const [name, value] = declaration.split(':', 2).map((part) => part.trim().toLowerCase());
    return name === 'mso-fit-shape-to-text' && ['t', 'true', '1'].includes(value ?? '');
  });
}

// Form controls and pictures share this part with the comment boxes.
function shapeSettings(shape: XmlNode): { address: string; settings: Comment } {
  const data = shape.children.find((n) => n.uri === excel && n.name === 'ClientData') ?? invalid();
  if (data.attrs.ObjectType !== 'Note') invalid();
  const row = point(child(data, 'Row')?.text),
    col = point(child(data, 'Column')?.text);
  checkRow(row);
  const textbox = child(shape, 'textbox');
  const autoSize = fitsText(textbox?.attrs.style);
  const sides = textbox?.attrs.inset?.split(',') ?? [];
  const inset = defaultInset.map((_, side) => margin(sides[side] ?? '', side));
  // Recognize both generators before validating explicit rectangles.
  // ExcelJS can place the generated box beyond the last row or column.
  const text = child(data, 'Anchor')
    ?.text.split(',', 9)
    .map((field) => field.trim())
    .join(', ');
  // A fitted box is compared with the size of its text once that is read.
  const anchor =
    !autoSize && (text === defaultAnchor(row, col) || text === defaultAnchor(row, col, false))
      ? undefined
      : text;
  const settings: Comment = {
    margins: {
      insetmode: shape.attrs['o:insetmode'] === 'custom' ? 'custom' : 'auto',
      inset,
    },
    protection: {
      locked: flag(child(data, 'Locked')?.text),
      lockText: flag(child(data, 'LockText')?.text),
    },
    editAs: child(data, 'MoveWithCells')
      ? 'absolute'
      : child(data, 'SizeWithCells')
        ? 'oneCells'
        : 'twoCells',
    ...(autoSize && { autoSize }),
  };
  copyNote(settings);
  if (anchor !== undefined && optional(() => copyNote({ anchor }))) settings.anchor = anchor;
  return { address: columnLabel(col) + row, settings };
}

function noteRuns(node: XmlNode) {
  // An empty comment keeps its settings and an editable list of runs.
  if (!node.children.length && !node.text.trim()) return [];
  const content = readString(node);
  return typeof content === 'string' ? [{ text: content }] : content.richText;
}

export function readNotes(sheet: Worksheet, comments: XmlNode, drawing?: XmlNode): void {
  const positions = new Map<string, Comment>();
  for (const shape of drawing?.children ?? []) {
    if (shape.uri !== vml || shape.name !== 'shape') continue;
    const note = optional(() => shapeSettings(shape));
    if (note && !positions.has(note.address)) positions.set(note.address, note.settings);
  }
  const boxes = sheetBoxes(sheet);
  const names = child(comments, 'authors');
  const authors = names ? children(names, 'author').map((node) => decodeText(node.text)) : [];
  const list = child(comments, 'commentList');
  for (const item of list ? children(list, 'comment') : [])
    optional(() => {
      const { row, col } = parseAddress(item.attrs.ref ?? invalid());
      const text = child(item, 'text');
      const texts = text ? noteRuns(text) : [];
      if (sheet.findCell(row, col)?.noteSnapshot !== undefined) invalid();
      let settings = positions.get(columnLabel(col) + row);
      if (settings?.autoSize) {
        const { anchor, ...rest } = settings;
        if (anchor === textAnchor(boxes, row, col, texts, settings.margins?.inset)) settings = rest;
      }
      const plain =
        texts.length === 1 &&
        !texts[0]!.font &&
        (!settings ||
          (!settings.autoSize &&
            settings.anchor === undefined &&
            settings.editAs === 'absolute' &&
            settings.margins?.insetmode === 'auto' &&
            settings.margins.inset?.every((value, i) => value === defaultInset[i]) &&
            settings.protection?.locked === 'True' &&
            settings.protection.lockText === 'True'));
      const note = copyNote(plain ? texts[0]!.text : { texts, ...settings });
      sheet.getCell(row, col).attachNote(note, authors[Number(item.attrs.authorId)] ?? '');
    });
}
