// The entries of a page tree and what the tree knows about a run of them.
//
// A page holds no page number, no index and no position on the sheet stack. Those follow from
// the pages before it, so they are sums of the tree. An inserted page then changes no other.

import type { Measure } from '../../store/story-index/persistent-sequence.ts';
import type { FlowToken } from './flow-token.ts';

/** The blocks that a page looked at: the one before its start, up to its furthest look-ahead. */
export interface PageReads {
  readonly from: string | null;
  readonly to: string | null;
}

/** What the filler answers for one page. The content is relative to the page. */
export interface PageFill<Content> {
  readonly start: FlowToken;
  readonly end: FlowToken;
  /** Sheet size, margins, header and footer room, first or even page: as one comparable key. */
  readonly environment: string;
  readonly reads: PageReads;
  /** Height on the sheet stack, with the gap below it. */
  readonly height: number;
  /** The number that this page restarts at (`w:pgNumType/@w:start`). */
  readonly restart?: number;
  /** The page looks different on an even and on an odd number. Absent when it never asked. */
  readonly parity?: 0 | 1;
  /** Sheets that belong to this page and carry no flow, such as a blank parity sheet. */
  readonly content: Content;
}

export interface PageEntry<Content> extends PageFill<Content> {
  readonly kind: 'page';
  /** Stable while the page is replaced by a new result for the same place. */
  readonly id: string;
  /** It read something that changed, or does not start where the page before it ends. */
  readonly dirty: boolean;
}

/** Blocks that no page holds yet, from the page before to the page after. Sizes are estimates. */
export interface GapEntry {
  readonly kind: 'gap';
  readonly pages: number;
  readonly height: number;
}

export type FlowEntry<Content> = PageEntry<Content> | GapEntry;

/** What the sums need of an entry. */
export type SummedEntry =
  Pick<PageEntry<unknown>, 'kind' | 'height' | 'dirty' | 'restart' | 'parity'> | GapEntry;

export interface PageSums {
  readonly pages: number;
  readonly height: number;
  /** Dirty pages and gaps. */
  readonly open: number;
  /** The number of the last page, when the run holds a restart. */
  readonly number: number | null;
  /**
   * Pages before the first restart of the run that depend on their parity, by the parity they
   * need of the run's FIRST page. One of the two groups is wrong wherever the run stands.
   */
  readonly loose: readonly [number, number];
  /** Pages after a restart that have the wrong parity. */
  readonly wrong: number;
}

export const NO_PAGES: PageSums = Object.freeze({
  pages: 0,
  height: 0,
  open: 0,
  number: null,
  loose: Object.freeze([0, 0]) as readonly [number, number],
  wrong: 0,
});

/** The number of the first page of a story without a restart. */
const FIRST_NUMBER = 1;
const parityOf = (value: number): 0 | 1 => (value & 1 ? 1 : 0);

export function sumsOfEntry(entry: SummedEntry): PageSums {
  if (entry.kind === 'gap')
    return { ...NO_PAGES, pages: entry.pages, height: entry.height, open: 1 };
  const { parity, restart } = entry;
  const restarted = restart !== undefined;
  return {
    pages: 1,
    height: entry.height,
    open: entry.dirty ? 1 : 0,
    number: restarted ? restart : null,
    loose: parity === undefined || restarted ? NO_PAGES.loose : parity === 0 ? [1, 0] : [0, 1],
    wrong: restarted && parity !== undefined && parity !== parityOf(restart) ? 1 : 0,
  };
}

export function joinPageSums(left: PageSums, right: PageSums): PageSums {
  if (left.pages === 0 && left.open === 0) return right;
  if (right.pages === 0 && right.open === 0) return left;
  let { loose, wrong } = left;
  const [even, odd] = right.loose;
  if (left.number === null) {
    loose = left.pages & 1 ? [loose[0] + odd, loose[1] + even] : [loose[0] + even, loose[1] + odd];
  } else wrong += parityOf(left.number + 1) === 1 ? even : odd;
  return {
    pages: left.pages + right.pages,
    height: left.height + right.height,
    open: left.open + right.open,
    number: right.number ?? (left.number === null ? null : left.number + right.pages),
    loose,
    wrong: wrong + right.wrong,
  };
}

export const PAGE_SUMS: Measure<SummedEntry, PageSums> = {
  empty: NO_PAGES,
  measure: sumsOfEntry,
  combine: joinPageSums,
};

/** Entries from the story's start that are not settled yet, wrong parity included. */
export function unsettledIn(sums: PageSums): number {
  return sums.open + sums.wrong + (parityOf(FIRST_NUMBER) === 1 ? sums.loose[0] : sums.loose[1]);
}

/** The displayed number of the page that follows a run which starts the story. */
export function numberAfter(sums: PageSums): number {
  return sums.number === null ? FIRST_NUMBER + sums.pages : sums.number + 1;
}
