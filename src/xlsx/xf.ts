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

export function flag(text: string | undefined): boolean | undefined {
  if (text === '1' || text === 'true') return true;
  if (text === '0' || text === 'false') return false;
  return undefined;
}

// Callers drop any other value outside the ranges of the model.
export function readAlignment({ attrs }: XmlNode): Alignment {
  const { horizontal, vertical, indent, readingOrder, textRotation } = attrs;
  const rotation = Number(textRotation);
  const wrapText = flag(attrs.wrapText),
    shrinkToFit = flag(attrs.shrinkToFit);
  return {
    ...(horizontal &&
      horizontal !== 'general' && {
        horizontal: horizontal as NonNullable<Alignment['horizontal']>,
      }),
    ...(vertical && {
      vertical: (vertical === 'center' ? 'middle' : vertical) as NonNullable<Alignment['vertical']>,
    }),
    ...(wrapText !== undefined && { wrapText }),
    ...(shrinkToFit !== undefined && { shrinkToFit }),
    ...(indent !== undefined && { indent: Number(indent) }),
    ...((readingOrder === '1' || readingOrder === '2') && {
      readingOrder: readingOrder === '2' ? 'rtl' : 'ltr',
    }),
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
export function readProtection({ attrs }: XmlNode): Protection {
  const locked = flag(attrs.locked),
    hidden = flag(attrs.hidden);
  return {
    ...(locked !== undefined && { locked }),
    ...(hidden !== undefined && { hidden }),
  };
}
