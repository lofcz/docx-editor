// How everything outside layout reads pages, and learns that they changed.
//
// No reader loops over all pages or keeps a list of them. It asks for a page by index, place
// or height, or it subscribes to what it shows. Sums and lookups cost the depth of the tree.

import type { PageRecord } from '../semantic-records.ts';
import type { FlowPlace } from './flow-token.ts';

/** A value that can still change while later pages are open. */
export interface Settling<Value> {
  readonly value: Value;
  readonly settled: boolean;
}

/**
 * What one sheet shows, without its place among the sheets. The corner of `box` is only an
 * origin: use differences to it. The place, index and number are in {@link PageView}. A page
 * that moved then keeps this object, and a reader that takes the origin for a place is wrong.
 */
export type SheetRecord = Omit<PageRecord, 'id' | 'index' | 'pageFieldSource'>;

export interface PageView {
  readonly id: string;
  readonly index: number;
  /** Top of the sheet on the stack. Derived when asked, never stored with the page. */
  readonly top: number;
  readonly height: number;
  readonly number: Settling<number>;
  /** Built when asked, from the page's boxes. The same object while nothing in it changed. */
  readonly record: SheetRecord;
}

/** Which pages a reader needs to be final before it may go on. */
export type SettleScope =
  | { readonly kind: 'page'; readonly index: number }
  | { readonly kind: 'range'; readonly from: number; readonly to: number }
  /** Page counts, export, print, contents tables, page references. */
  | { readonly kind: 'all' };

export interface LayoutReader {
  readonly revision: number;
  readonly pageCount: Settling<number>;
  readonly height: Settling<number>;
  page(index: number): PageView | undefined;
  pageById(id: string): PageView | undefined;
  pageAtHeight(y: number): PageView | undefined;
  /** The page that shows a place. Undefined while that part is not laid out. */
  pageOf(place: FlowPlace): PageView | undefined;
  isSettled(scope: SettleScope): boolean;
}
