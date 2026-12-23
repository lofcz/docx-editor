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
  /**
   * The number of the page after this one, where it does not count on: a section that restarts
   * on a sheet it shares. The sheet keeps its own number, and only later sheets show the restart.
   */
  readonly continuesAt?: number;
  /**
   * What the page read of its place (`PageCounts`), as even (0) or odd (1). Absent when it never
   * asked. A page whose place gives another answer is filled again. `parity` is of its number;
   * a number that the page restarts at depends on no other page.
   */
  readonly parity?: 0 | 1;
  /** Of the sequence before a restart of the page itself. */
  readonly sequenceParity?: 0 | 1;
  readonly sheetParity?: 0 | 1;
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
  | Pick<
      PageEntry<unknown>,
      | 'kind'
      | 'height'
      | 'dirty'
      | 'restart'
      | 'continuesAt'
      | 'parity'
      | 'sequenceParity'
      | 'sheetParity'
    >
  | GapEntry;

/** What the pages before a page say about its place, when it restarts nothing itself. */
export interface PageCounts {
  /** The displayed number. */
  readonly number: number;
  /** The same without `continuesAt`: the order of facing sheets does not follow those. */
  readonly sequence: number;
  /** Pages before it. */
  readonly index: number;
}

/** One way to count a run of pages, and the pages that depend on whether the count is even. */
export interface CountRun {
  /** The count of the last page, when the run sets it itself. */
  readonly last: number | null;
  /**
   * Pages before the run sets its count that depend on their parity, by the parity they need of
   * the run's FIRST page. One of the two groups is wrong wherever the run stands.
   */
  readonly loose: readonly [number, number];
  /** Pages after that with the wrong parity. */
  readonly wrong: number;
}

export interface PageSums {
  readonly pages: number;
  readonly height: number;
  /** Dirty pages and gaps. */
  readonly open: number;
  readonly number: CountRun;
  readonly sequence: CountRun;
  /** Never set by a page, so `last` stays null. */
  readonly sheet: CountRun;
}

const NO_COUNT: CountRun = Object.freeze({
  last: null,
  loose: Object.freeze([0, 0]) as readonly [number, number],
  wrong: 0,
});

export const NO_PAGES: PageSums = Object.freeze({
  pages: 0,
  height: 0,
  open: 0,
  number: NO_COUNT,
  sequence: NO_COUNT,
  sheet: NO_COUNT,
});

/** The first page of a story without a restart. */
const FIRST: PageCounts = Object.freeze({ number: 1, sequence: 1, index: 0 });
const parityOf = (value: number): 0 | 1 => (value & 1 ? 1 : 0);

function countOfPage(parity: 0 | 1 | undefined, last: number | undefined): CountRun {
  if (parity === undefined && last === undefined) return NO_COUNT;
  return {
    last: last ?? null,
    loose: parity === undefined ? NO_COUNT.loose : parity === 0 ? [1, 0] : [0, 1],
    wrong: 0,
  };
}

export function sumsOfEntry(entry: SummedEntry): PageSums {
  if (entry.kind === 'gap')
    return { ...NO_PAGES, pages: entry.pages, height: entry.height, open: 1 };
  const { restart, continuesAt } = entry;
  return {
    pages: 1,
    height: entry.height,
    open: entry.dirty ? 1 : 0,
    number: countOfPage(
      restart === undefined ? entry.parity : undefined,
      continuesAt === undefined ? restart : continuesAt - 1
    ),
    sequence: countOfPage(entry.sequenceParity, restart),
    sheet: countOfPage(entry.sheetParity, undefined),
  };
}

function joinCounts(left: CountRun, leftPages: number, right: CountRun, rightPages: number) {
  let { loose, wrong } = left;
  const [even, odd] = right.loose;
  if (left.last === null) {
    loose = leftPages & 1 ? [loose[0] + odd, loose[1] + even] : [loose[0] + even, loose[1] + odd];
  } else wrong += parityOf(left.last + 1) === 1 ? even : odd;
  return {
    last: right.last ?? (left.last === null ? null : left.last + rightPages),
    loose,
    wrong: wrong + right.wrong,
  };
}

export function joinPageSums(left: PageSums, right: PageSums): PageSums {
  if (left.pages === 0 && left.open === 0) return right;
  if (right.pages === 0 && right.open === 0) return left;
  const { pages, number, sequence, sheet } = left;
  // Most pages set no count and read no parity.
  return {
    pages: pages + right.pages,
    height: left.height + right.height,
    open: left.open + right.open,
    number:
      number === NO_COUNT && right.number === NO_COUNT
        ? NO_COUNT
        : joinCounts(number, pages, right.number, right.pages),
    sequence:
      sequence === NO_COUNT && right.sequence === NO_COUNT
        ? NO_COUNT
        : joinCounts(sequence, pages, right.sequence, right.pages),
    sheet:
      sheet === NO_COUNT && right.sheet === NO_COUNT
        ? NO_COUNT
        : joinCounts(sheet, pages, right.sheet, right.pages),
  };
}

export const PAGE_SUMS: Measure<SummedEntry, PageSums> = {
  empty: NO_PAGES,
  measure: sumsOfEntry,
  combine: joinPageSums,
};

/** Entries from the story's start that are not settled yet, wrong parity included. */
export function unsettledIn({ open, number, sequence, sheet }: PageSums): number {
  // A story opens at an odd number (`FIRST`), on sheet 0.
  return (
    open +
    number.wrong +
    number.loose[0] +
    sequence.wrong +
    sequence.loose[0] +
    sheet.wrong +
    sheet.loose[1]
  );
}

/** The place of the page that follows a run which starts the story. */
export function countsAfter({ pages, number, sequence }: PageSums): PageCounts {
  const after = ({ last }: CountRun, first: number): number =>
    last === null ? first + pages : last + 1;
  return {
    number: after(number, FIRST.number),
    sequence: after(sequence, FIRST.sequence),
    index: pages,
  };
}

/** The place after one page that stands at `place`. */
export function countsAfterPage(
  { restart, continuesAt }: Pick<PageFill<unknown>, 'restart' | 'continuesAt'>,
  { number, sequence, index }: PageCounts
): PageCounts {
  return {
    number: continuesAt ?? (restart ?? number) + 1,
    sequence: (restart ?? sequence) + 1,
    index: index + 1,
  };
}

/** The displayed number of the page that follows a run which starts the story. */
export const numberAfter = (sums: PageSums): number => countsAfter(sums).number;

/** Whether a page was filled for another parity than its place has now. */
export function readsWrongParity(
  page: Pick<PageFill<unknown>, 'restart' | 'parity' | 'sequenceParity' | 'sheetParity'>,
  counts: PageCounts
): boolean {
  const differs = (parity: 0 | 1 | undefined, count: number): boolean =>
    parity !== undefined && parity !== parityOf(count);
  return (
    (page.restart === undefined && differs(page.parity, counts.number)) ||
    differs(page.sequenceParity, counts.sequence) ||
    differs(page.sheetParity, counts.index)
  );
}
