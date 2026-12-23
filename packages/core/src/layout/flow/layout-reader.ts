// How everything outside layout reads pages, and learns that they changed.
//
// No reader loops over all pages or keeps a list of them. It asks for a page by index, place
// or height, or it subscribes to what it shows. Sums and lookups cost the depth of the tree.

import type { SequenceChange } from '../../store/story-index/sequence-diff.ts';
import type { StoryFacts } from '../../store/story-index/story-facts.ts';
import type { PageRecord } from '../semantic-records.ts';
import type { FlowPlace } from './flow-token.ts';

/** A value that can still change while later pages are open. */
export interface Settling<Value> {
  readonly value: Value;
  readonly settled: boolean;
}

export interface PageView {
  readonly id: string;
  readonly index: number;
  /** Top of the sheet on the stack. Derived when asked, never stored with the page. */
  readonly top: number;
  readonly height: number;
  readonly number: Settling<number>;
  /** Built when asked, from the page's boxes. The same object while nothing in it changed. */
  readonly record: PageRecord;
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

/** One publish. Changes name pages by index in the version before and in the new one. */
export interface LayoutChange {
  readonly before: LayoutReader;
  readonly after: LayoutReader;
  readonly pages: readonly SequenceChange[];
  /** Boxes with new content in pages that stay as they are: the path of a plain key. */
  readonly boxes: readonly { readonly block: string; readonly page: number }[];
  readonly facts: ReadonlySet<keyof StoryFacts>;
  /** Everything is final since this change. Page totals and references may be written now. */
  readonly settledAll: boolean;
}

export interface LayoutInterest {
  /** Pages by index; absent for a reader of facts or totals only. */
  readonly pages?: () => { readonly from: number; readonly to: number };
  readonly facts?: ReadonlySet<keyof StoryFacts>;
  readonly totals?: true;
}

/** In this order. Work of a higher level goes first after every step. */
export type LayoutPriority = 'caret' | 'visible' | 'ahead' | 'rest';

/** One view of a document: the editor, or its paper. Views share boxes and equal pages. */
export interface LayoutView {
  readonly kind: 'editor' | 'paper';
  readonly reader: LayoutReader;
  subscribe(interest: LayoutInterest, listener: (change: LayoutChange) => void): () => void;
  /** The visible band. A band that is not laid out opens there at once, from a certain start. */
  show(band: { readonly top: number; readonly bottom: number }): void;
  /** Host state of this view: folded blocks and room for widgets. Paper has none. */
  setFolded(controls: ReadonlySet<string>): void;
  setReservations(room: ReadonlyMap<string, number>): void;
  /**
   * The one barrier. Finishes the pages of the scope now, or in slices until `signal` stops
   * it. Export, print, page totals and tests use it; saving does not, it reads the tree.
   */
  settle(scope: SettleScope): LayoutReader;
  settleInSlices(scope: SettleScope, signal?: AbortSignal): Promise<LayoutReader>;
}
