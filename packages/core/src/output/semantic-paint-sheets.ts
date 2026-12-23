// Which sheets one paint draws, and where each of them stands.
//
// Paint reads the pages of a layout by index, height and id. It never walks all of them: the
// sheets near the view are in the DOM, and the pages layer gets its height from the page tree.

import type { LayoutPages } from '../layout/flow/view/layout-pages.ts';
import type { PageView } from '../layout/flow/layout-reader.ts';
import type { PageRecord } from '../layout/semantic-records.ts';

/** Empty sheets kept on each side of the painted ones, so a quick scroll meets paper. */
const PAPER_AROUND = 8;

const NONE: ReadonlySet<number> = new Set();

export interface DrawnSheet {
  readonly view: PageView;
  /** False for a sheet of empty paper. */
  readonly materialized: boolean;
  /** The sheet can stay as it was painted, whatever it shows now. */
  readonly waits: boolean;
}

/** The painted sheets with paper around them, in order. Without a viewport: every sheet. */
export function sheetsToDraw(
  pages: LayoutPages,
  materialize: ReadonlySet<number> | undefined,
  waiting: ReadonlySet<number> = NONE
): readonly DrawnSheet[] {
  const all = materialize
    ? new Set<number>()
    : new Set(Array.from({ length: pages.count }, (_, at) => at));
  for (const index of [...(materialize ?? []), ...waiting]) {
    const from = Math.max(0, index - PAPER_AROUND);
    const to = Math.min(pages.count, index + PAPER_AROUND + 1);
    for (let at = from; at < to; at += 1) all.add(at);
  }
  return [...all]
    .sort((left, right) => left - right)
    .map((index) => ({
      view: pages.page(index)!,
      materialized: (materialize?.has(index) ?? true) || waiting.has(index),
      waits: waiting.has(index),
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
