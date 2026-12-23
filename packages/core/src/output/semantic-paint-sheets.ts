// Which sheets one paint draws, and where each of them stands.
//
// Paint reads the pages of a layout by index, height and id. It never walks all of them: the
// sheets near the view are in the DOM, and the pages layer gets its height from the page tree.

import type { LayoutPages } from '../layout/flow/view/layout-pages.ts';
import type { PageView } from '../layout/flow/layout-reader.ts';
import { lateLinesOf } from '../layout/late-lines.ts';
import {
  paragraphFragmentsOfBlocks,
  type BlockFragmentRecord,
  type PageRecord,
} from '../layout/semantic-records.ts';

/** Empty sheets kept on each side of the painted ones, so a quick scroll meets paper. */
const PAPER_AROUND = 8;

const NONE: ReadonlySet<number> = new Set();

export interface DrawnSheet {
  readonly view: PageView;
  /** False for a sheet of empty paper. */
  readonly materialized: boolean;
  /** The sheet can stay as it was painted, whatever it shows now. */
  readonly waits: boolean;
  /** The same for a sheet away from the view. It is dropped when it cannot stay. */
  readonly rests: boolean;
  /** The browser leaves out what is in the sheet. */
  readonly leftOut: boolean;
  /** How much a sheet out of view takes on in this paint, in the measure of `weightOf`. */
  readonly grows?: number;
}

/** A sheet that is painted in steps, so that no step takes long. */
export interface GrowingSheet {
  readonly index: number;
  readonly weight: number;
}

/** About how many elements a block paints: its lines, and the runs in them. */
function weightOf(block: BlockFragmentRecord): number {
  let weight = 1;
  for (const paragraph of block.kind === 'paragraph'
    ? [block]
    : paragraphFragmentsOfBlocks([block], true)) {
    const late = lateLinesOf(paragraph)?.source;
    if (late) weight += late.count + late.spans();
    else for (const line of paragraph.lines) weight += 1 + line.spans.length;
  }
  return weight;
}

const weights = new WeakMap<PageView['record'], number>();

/** The least that a sheet weighs, for its paper, header and footer. */
const SHEET_WEIGHT = 100;

/** The weight of a whole sheet, in the measure of `weightOf`. */
export function sheetWeight(record: PageView['record']): number {
  let weight = weights.get(record);
  if (weight === undefined) {
    const blocks = record.fragments.reduce((sum, block) => sum + weightOf(block), 0);
    weight = Math.max(SHEET_WEIGHT, blocks);
    weights.set(record, weight);
  }
  return weight;
}

const parts = new WeakMap<PageRecord, PageRecord>();

/** What of a sheet is in view, in the heights of its text area. */
export interface SheetBand {
  readonly top: number;
  readonly bottom: number;
}

export function isInBand({ box }: BlockFragmentRecord, { top, bottom }: SheetBand): boolean {
  return box.y < bottom && box.y + box.height > top;
}

/** What a finished sheet that changed takes on at once out of view: a key changes no more. */
export const CHANGED_AT_ONCE = 20;

/** The page with the blocks that it `shows`, and the next others up to a weight. */
export function partOfPage(
  page: PageRecord,
  shows: (block: BlockFragmentRecord) => boolean,
  weight = 0
): PageRecord {
  let taken = 0;
  const fragments = page.fragments.filter((block) => {
    if (shows(block)) return true;
    if (weight === 0 || taken >= weight) return false;
    taken += weightOf(block);
    return true;
  });
  if (fragments.length === page.fragments.length) return page;
  const last = parts.get(page);
  if (
    last?.fragments.length === fragments.length &&
    fragments.every((block, at) => block === last.fragments[at])
  )
    return last;
  const part = { ...page, fragments };
  parts.set(page, part);
  return part;
}

/** The painted sheets with paper around them, in order. Without a viewport: every sheet. */
export function sheetsToDraw(
  pages: LayoutPages,
  materialize: ReadonlySet<number> | undefined,
  waiting: ReadonlySet<number> = NONE,
  growing?: GrowingSheet,
  resting: ReadonlySet<number> = NONE,
  leftOut: ReadonlySet<number> = NONE
): readonly DrawnSheet[] {
  const all = materialize
    ? new Set<number>()
    : new Set(Array.from({ length: pages.count }, (_, at) => at));
  for (const index of [...(materialize ?? []), ...waiting, ...(growing ? [growing.index] : [])]) {
    const from = Math.max(0, index - PAPER_AROUND);
    const to = Math.min(pages.count, index + PAPER_AROUND + 1);
    for (let at = from; at < to; at += 1) all.add(at);
  }
  for (const index of resting) all.add(index);
  return [...all]
    .sort((left, right) => left - right)
    .map((index) => ({
      view: pages.page(index)!,
      materialized:
        (materialize?.has(index) ?? true) ||
        waiting.has(index) ||
        resting.has(index) ||
        growing?.index === index,
      waits: waiting.has(index),
      rests: resting.has(index),
      leftOut: leftOut.has(index),
      ...(growing?.index === index ? { grows: growing.weight } : {}),
    }));
}

/** The paint context of the blocks and furniture of one sheet. */
export function sheetContext<T extends object>(options: T, page: PageRecord) {
  return {
    ...options,
    paintInstance: page.id,
    tabLeaderOriginXPt: page.contentBox.x - page.box.x,
  };
}
