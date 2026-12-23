// Which sheet to build while the writer rests.
//
// A jump of the scrollbar can go to any sheet. Building one there takes longer than a frame, so the
// editor builds the sheets around the view beforehand, when nobody waits for anything: the nearest
// first, as many as may stay in the page.

import type { LayoutPages } from '../layout/flow/view/layout-pages.ts';
import type { PageView } from '../layout/flow/layout-reader.ts';
import { sheetWeight } from '../output/semantic-paint-sheets.ts';

/** No sheet farther away has room beside the ones between: each weighs something. */
const FARTHEST = 12;

/**
 * The nearest sheet away from the view that is missing or stale, or undefined when all stand that
 * there is room for.
 */
export function sheetAhead({
  now,
  near,
  resting,
  room,
  width,
  down,
  canStay,
}: {
  readonly now: LayoutPages;
  readonly near: ReadonlySet<number>;
  /** The sheets away from the view that stand already. `room` is what they and the near ones leave. */
  readonly resting: ReadonlySet<number>;
  readonly room: number;
  /** The widest sheet near the view. One in landscape must not widen the page around it. */
  readonly width: number;
  /** Whether the reader went down last: of two sheets as near, that side goes first. */
  readonly down: boolean;
  /** Whether the sheet that stands for a page can stay as it is. */
  canStay(page: PageView): boolean;
}): number | undefined {
  const seen = new Set(near);
  for (let by = 1; by <= FARTHEST; by += 1)
    for (const index of near)
      for (const at of down ? [index + by, index - by] : [index - by, index + by]) {
        if (at < 0 || seen.has(at)) continue;
        seen.add(at);
        const page = now.page(at);
        if (!page || page.record.box.width > width) continue;
        if (resting.has(at)) {
          if (!canStay(page)) return at;
        } else return sheetWeight(page.record) <= room ? at : undefined;
      }
  return undefined;
}
