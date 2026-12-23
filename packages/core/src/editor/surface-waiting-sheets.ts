// Sheets out of view wait for a pause of the keys.
//
// The surface keeps a sheet beside the view built, so that a scroll meets text. An Enter often
// moves a line to the next sheet and moves all of its blocks, and nobody sees that sheet. Such a
// sheet keeps what it showed. It is painted when the keys pause, and at once when the reader
// scrolls or the caret goes there: to the surface it counts as a sheet that is not built.

import type { LayoutPages } from '../layout/flow/view/layout-pages.ts';
import type { HostTimers } from './host-realm.ts';

/** How long after the last key the sheets out of view are painted. */
const PAUSE_MS = 300;
const NONE: ReadonlySet<number> = new Set();

export interface SheetSplit {
  /** The sheets that this paint brings up to date. */
  readonly painted: ReadonlySet<number>;
  /** The sheets that stay in the page with what they showed. */
  readonly waiting: ReadonlySet<number>;
}

export interface WaitingSheets {
  /** Whether a sheet near the view is not up to date, or not built yet. */
  any(): boolean;
  /** Which of the sheets `near` the view the next paint can leave for later. */
  split(input: {
    /** The pages of the last paint, and the sheets that were up to date after it. */
    readonly before: LayoutPages;
    readonly built: ReadonlySet<number>;
    readonly now: LayoutPages;
    readonly near: ReadonlySet<number>;
    /** The sheets on the screen and those of the selection. Asked only when a sheet changed. */
    inView(): ReadonlySet<number> | undefined;
  }): SheetSplit;
  /** What the paint after `split` really left. It paints a sheet that could wait when it must. */
  left(pages: ReadonlySet<number>): void;
  /** Every sheet near the view is up to date again. */
  done(): void;
  destroy(): void;
}

export function createWaitingSheets(deps: {
  readonly timers: Pick<HostTimers, 'setTimeout' | 'clearTimeout'>;
  /** Whether keys wait in the browser. */
  inputPending(): boolean;
  /** Paints all sheets near the view. */
  paint(): void;
}): WaitingSheets {
  let waiting = NONE;
  /** A sheet near the view is not built at all. */
  let missing = false;
  let timer: number | null = null;
  const stop = (): void => {
    if (timer !== null) deps.timers.clearTimeout(timer);
    timer = null;
  };
  const start = (): void => {
    stop();
    timer = deps.timers.setTimeout(() => {
      timer = null;
      if (deps.inputPending()) start();
      else deps.paint();
    }, PAUSE_MS);
  };
  const done = (): void => {
    waiting = NONE;
    missing = false;
    stop();
  };
  return {
    any: () => missing || waiting.size > 0,
    split({ before, built, now, near, inView }) {
      const painted = new Set<number>();
      const left = new Set<number>();
      let view: ReadonlySet<number> | undefined;
      missing = false;
      for (const index of near) {
        const page = now.page(index);
        // The view can name a sheet that the document has no more.
        if (!page) continue;
        const was = before.pageById(page.id);
        const current = was !== undefined && built.has(was.index);
        const stands = current || (was !== undefined && waiting.has(was.index));
        if (current && was.record === page.record) {
          painted.add(index);
          continue;
        }
        view ??= inView() ?? near;
        if (view.has(index)) painted.add(index);
        else if (!stands) missing = true;
        // A sheet at another place is painted, so that no old one stands in the way.
        else if (was!.index === index && was!.top === page.top) left.add(index);
        else painted.add(index);
      }
      waiting = left;
      if (missing || left.size > 0) start();
      else stop();
      return { painted, waiting };
    },
    left(pages) {
      waiting = pages;
      if (!missing && pages.size === 0) stop();
    },
    done,
    destroy: done,
  };
}
