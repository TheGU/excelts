import { MAX_COLUMNS, MAX_ROWS } from '../core/address.js';
import { boxCorners, type AnchorWorksheet } from '../core/anchor.js';
import type { RichText } from '../core/value.js';

// Excel does not fit a note box when it opens a file, so the size is estimated.
// Widths are fractions of the font size, a little wider than Tahoma's so that
// text is not cut off.
const widths = new Float32Array(128).fill(0.58);
for (const [characters, width] of [
  ["ijlI.,:;'!|", 0.3],
  [' frt()[]{}-/\\"`', 0.42],
  ['ABCDEFGHJKLNOPQRSTUVXYZ', 0.7],
  ['mwM', 0.88],
  ['W@%&', 1],
] as const)
  for (const character of characters) widths[character.charCodeAt(0)] = width;
// East Asian characters take a full square, and lines can break between them.
const wide =
  /[\u1100-\u115F\u2E80-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFF60\uFFE0-\uFFE6\u{1F300}-\u{1FAFF}\u{20000}-\u{3FFFD}]/u;
// Marks and format characters add no width.
const invisible = /[\p{Mn}\p{Me}\p{Cf}]/u;

const boxWidth = 300;
// Keeps the walk over rows short for extreme input.
const maxSide = 20_000;
// The border and a little air.
const slack = 6;

function measure(runs: readonly RichText[], limit: number) {
  let widest = 0,
    height = 0,
    line = 0,
    word = 0,
    lineHeight = 0,
    wordHeight = 0,
    last = 0;
  for (const { text, font } of runs) {
    const em = ((font?.size || 9) * 96) / 72;
    const bold = font?.bold ? 1.17 : 1;
    last = em * 1.25;
    for (let i = 0; i < text.length; i++) {
      const code = text.codePointAt(i)!;
      if (code > 0xffff) i++;
      if (code === 10) {
        height += lineHeight || last;
        line = word = lineHeight = wordHeight = 0;
        continue;
      }
      let square = false;
      let width: number;
      if (code < 128) width = code === 13 ? 0 : em * bold * widths[code]!;
      else {
        const character = String.fromCodePoint(code);
        square = wide.test(character);
        width = invisible.test(character) ? 0 : em * bold * (square ? 1.05 : 0.62);
      }
      const space = code === 32 || code === 9;
      if (!space && line > 0 && line + width > limit) {
        // Carry the unfinished word to the next line, unless it fills this one.
        if (word < line && word + width <= limit) {
          line = word;
          height += lineHeight;
          lineHeight = wordHeight;
        } else {
          height += lineHeight;
          line = word = lineHeight = wordHeight = 0;
        }
      }
      line += width;
      word += width;
      lineHeight = Math.max(lineHeight, last);
      wordHeight = Math.max(wordHeight, last);
      if (!space) widest = Math.max(widest, line);
      if (space || square || code === 45) word = wordHeight = 0;
    }
  }
  return { width: Math.min(widest, limit), height: height + (lineHeight || last || 15) };
}

/** The VML anchor of a box that fits the text, starting at the given cell corner. */
export function fitAnchor(
  sheet: AnchorWorksheet,
  left: number,
  top: number,
  runs: readonly RichText[],
  inset: readonly number[],
): string {
  // Margins are in centimeters, from the left clockwise.
  const pixels = 96 / 2.54;
  const sides = (inset[0]! + inset[2]!) * pixels + slack;
  const ends = (inset[1]! + inset[3]!) * pixels + slack;
  const text = measure(runs, Math.max(20, boxWidth - sides));
  const side = (length: number) => Math.min(maxSide, Math.ceil(length));
  const emu = 9525;
  const [from, to] = boxCorners(
    sheet,
    {
      nativeCol: Math.min(left, MAX_COLUMNS - 1),
      nativeColOff: 6 * emu,
      nativeRow: Math.min(top, MAX_ROWS - 1),
      nativeRowOff: 14 * emu,
    },
    side(text.width + sides) * emu,
    side(text.height + ends) * emu,
  );
  const corner = (at: typeof from) =>
    `${at.nativeCol}, ${Math.round(at.nativeColOff / emu)}, ${at.nativeRow}, ${Math.round(at.nativeRowOff / emu)}`;
  return `${corner(from)}, ${corner(to)}`;
}
