import type { Alignment, Protection } from '../core/style.js';
import type { XmlNode } from './reader/node.js';

export function alignmentXml({
  horizontal,
  vertical,
  wrapText,
  shrinkToFit,
  indent,
  readingOrder,
  textRotation,
}: Alignment): string {
  const rotation =
    textRotation === 'vertical'
      ? 255
      : textRotation === undefined || Math.abs(textRotation) > 90
        ? undefined
        : textRotation < 0
          ? 90 - textRotation
          : textRotation;
  const attrs = [
    horizontal && `horizontal="${horizontal}"`,
    vertical && `vertical="${vertical === 'middle' ? 'center' : vertical}"`,
    wrapText !== undefined && `wrapText="${+wrapText}"`,
    shrinkToFit !== undefined && `shrinkToFit="${+shrinkToFit}"`,
    indent !== undefined && indent >= 0 && `indent="${indent}"`,
    readingOrder && `readingOrder="${readingOrder === 'rtl' ? 2 : 1}"`,
    rotation !== undefined && `textRotation="${rotation}"`,
  ].filter(Boolean);
  return attrs.length ? `<alignment ${attrs.join(' ')}/>` : '';
}

function flag(text: string): boolean {
  if (text === '1' || text === 'true') return true;
  if (text === '0' || text === 'false') return false;
  throw new RangeError('Invalid style flag');
}

export function readAlignment({ attrs }: XmlNode): Alignment {
  const { horizontal, vertical, wrapText, shrinkToFit, indent, readingOrder, textRotation } = attrs;
  const rotation = Number(textRotation);
  if (
    textRotation !== undefined &&
    rotation !== 255 &&
    (!Number.isInteger(rotation) || rotation < 0 || rotation > 180)
  )
    throw new RangeError('Invalid rotation');
  if (readingOrder !== undefined && !['0', '1', '2'].includes(readingOrder))
    throw new RangeError('Invalid reading order');
  return {
    ...(horizontal &&
      horizontal !== 'general' && {
        horizontal: horizontal as NonNullable<Alignment['horizontal']>,
      }),
    ...(vertical && {
      vertical: (vertical === 'center' ? 'middle' : vertical) as NonNullable<Alignment['vertical']>,
    }),
    ...(wrapText !== undefined && { wrapText: flag(wrapText) }),
    ...(shrinkToFit !== undefined && { shrinkToFit: flag(shrinkToFit) }),
    ...(indent !== undefined && { indent: Number(indent) }),
    ...(readingOrder &&
      readingOrder !== '0' && { readingOrder: readingOrder === '2' ? 'rtl' : 'ltr' }),
    ...(textRotation !== undefined && {
      textRotation: rotation === 255 ? 'vertical' : rotation > 90 ? 90 - rotation : rotation,
    }),
  };
}
export function protectionXml({ locked, hidden }: Protection): string {
  const lock = locked === undefined ? '' : ` locked="${+locked}"`;
  const hide = hidden === undefined ? '' : ` hidden="${+hidden}"`;
  return `<protection${lock}${hide}/>`;
}
export function readProtection({ attrs: { locked, hidden } }: XmlNode): Protection {
  return {
    ...(locked !== undefined && { locked: flag(locked) }),
    ...(hidden !== undefined && { hidden: flag(hidden) }),
  };
}
