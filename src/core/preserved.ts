import type { IAnchor } from './anchor.js';
import type { CellStyle } from './style.js';

/** The corner of a drawing anchor, in place of its `from` or `to` element. */
export type CornerSlot = Pick<
  IAnchor,
  'nativeCol' | 'nativeColOff' | 'nativeRow' | 'nativeRowOff'
> & {
  readonly slot: 'corner';
  readonly element: 'from' | 'to';
  /** The namespace prefix of the element. Empty for the default namespace. */
  readonly prefix: string;
};

/** An attribute that refers to something the writer numbers again. */
export type AttributeSlot = { readonly attribute: string } & (
  | { readonly slot: 'relationship'; readonly id: string }
  | { readonly slot: 'differential'; readonly style: CellStyle }
  | { readonly slot: 'numberFormat'; readonly code: string }
  | { readonly slot: 'cache'; readonly id: number }
);
export type KeptSlot = CornerSlot | AttributeSlot;

/** Markup of a loaded file, with a slot at each place that depends on the rest of the saved one. */
export type KeptXml = readonly (string | KeptSlot)[];
