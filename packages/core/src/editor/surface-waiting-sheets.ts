// Sheets out of view wait for a pause of the keys, and new ones are built in steps.
//
// The surface keeps a sheet beside the view built, so that a scroll meets text. An Enter often
// moves a line to the next sheet and moves all of its blocks, and nobody sees that sheet. Such a
// sheet keeps what it showed until the keys pause. A scroll brings a new sheet near the view, and
// building it at once takes longer than a frame: it takes on a few blocks after each frame. What
// comes into view is painted at once. To the surface a sheet that waits, or is not finished, counts
// as one that is not built.
//
// The surface scrolls by itself when an Enter pushes the caret out of view. That is a key and not a
// reader who scrolls: a new sheet is built then, but one that shows an earlier layout still waits.
//
// Finished sheets stay around the view up to a bound, so a jump back finds them. A document that
// fits under the bound as a whole is completed once keys and scrolling rest. A kept sheet that is
// not near the view is not brought up to date for a key: that waits until it comes near.

import type { LayoutPages } from "../layout/flow/view/layout-pages.ts";
import {
  sheetWeight,
  type GrowingSheet,
} from "../output/semantic-paint-sheets.ts";
import type { HostTimers } from "./host-realm.ts";

/**
 * How long after the last key the sheets out of view are painted. Nobody sees them, and a scroll
 * paints them at once, so the wait is longer than the pauses between words and thoughts: a painted
 * sheet is changed again by the next Enter.
 */
const PAUSE_MS = 2000;
/** How long a step builds. The browser then needs about as long to show it. */
const BUILD_MS = 4;
/** Blocks of a step, by the weight that paint gives them: at first, at least and at most. */
const WEIGHT = { first: 60, least: 20, most: 4000 };
/** What stays built, in the same measure: at most twelve sheets, or about 2,700 elements. */
const KEPT_WEIGHT = 1200;
const NONE: ReadonlySet<number> = new Set();

/**
 * The sheets around those `near` the view that can stay built, nearest first, and whether that is
 * the whole document. A sheet wider than those near the view would widen the page, so it goes.
 */
function reachOf(
  now: LayoutPages,
  near: ReadonlySet<number>,
): { readonly around: readonly number[]; readonly all: boolean } {
  const around: number[] = [];
  const seen = new Set<number>();
  let room = KEPT_WEIGHT;
  let width = 0;
  for (const index of near) {
    const page = now.page(index);
    if (!page) continue;
    seen.add(index);
    room -= sheetWeight(page.record);
    width = Math.max(width, page.record.box.width);
  }
  // The view and the caret can be far apart, so the reach grows around each of them.
  for (const from of seen) {
    for (const index of [from - 1, from + 1]) {
      const page = seen.has(index) ? undefined : now.page(index);
      if (!page) continue;
      room -= sheetWeight(page.record);
      if (room < 0) return { around, all: false };
      seen.add(index);
      if (page.record.box.width <= width) around.push(index);
    }
  }
  return { around, all: room >= 0 && near.size + around.length === now.count };
}

export interface SheetSplit {
  /** The sheets that this paint brings up to date. */
  readonly painted: ReadonlySet<number>;
  /** The sheets that stay in the page with what they showed. */
  readonly waiting: ReadonlySet<number>;
  /** The sheet that takes on more blocks in this paint. */
  readonly growing?: GrowingSheet;
}

/** The reader moves the view, or the surface does it to show the caret. */
export type ScrolledBy = "reader" | "caret";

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
    /** Who moved the view. Without a scroll the steps wait for a pause of the keys. */
    readonly scrolled: ScrolledBy | null;
  }): SheetSplit;
  /**
   * What the paint after `split` really left, and how long it built. It paints a sheet that could
   * wait when it must.
   */
  left(pages: ReadonlySet<number>, builtMs: number): void;
  /** The view moves over sheets that are built: the steps no longer wait for a pause. */
  scrolled(by: ScrolledBy): void;
  /** Every sheet near the view is up to date again. */
  done(): void;
  destroy(): void;
}

export function createWaitingSheets(deps: {
  readonly timers: Pick<
    HostTimers,
    | "setTimeout"
    | "clearTimeout"
    | "requestAnimationFrame"
    | "cancelAnimationFrame"
  >;
  now(): number;
  /** Whether keys wait in the browser. */
  inputPending(): boolean;
  /** Paints one step. */
  paint(): void;
}): WaitingSheets {
  const { timers } = deps;
  let waiting = NONE;
  /** A sheet near the view is not built at all. */
  let missing = false;
  /** One near the view shows an earlier layout, or a part of its blocks. */
  let owed = false;
  /** One near the view is not built, or not finished. */
  let fresh = false;
  /** The document may be built as a whole, and a sheet far from the view is not. */
  let spare = false;
  let nearby = NONE;
  /** Ids of the sheets that were not built before and show a part of their blocks. */
  const unfinished = new Set<string>();
  let growingId = "";
  /** Whether the step that comes next leaves alone the sheets that show an earlier layout. */
  let onlyNew = false;
  let cancel: (() => void) | null = null;
  let soon = false;
  /** Set while the paint of a step runs. */
  let step = false;
  let growing: number | null = null;
  let weight = WEIGHT.first;
  let builtMs = 0;
  let firstInView = 0;
  let down = true;

  const any = (): boolean => missing || owed;
  const stop = (): void => {
    cancel?.();
    cancel = null;
    soon = false;
  };
  function run(): void {
    stop();
    if (!any() && !spare) return;
    if (deps.inputPending()) return onlyNew ? afterFrame() : pause();
    const began = deps.now();
    builtMs = 0;
    step = true;
    try {
      deps.paint();
    } finally {
      step = false;
    }
    // Every step also reads the view and places the selection. A slow computer gets longer steps,
    // so that it does not spend its time on that.
    const around = deps.now() - began - builtMs;
    const goal = Math.max(BUILD_MS, around) / Math.max(builtMs, 0.1);
    // A step that ended its sheet did less than it was allowed.
    const more = growing !== null && waiting.has(growing);
    const factor = Math.min(more ? 1.5 : 1, Math.max(0.5, goal));
    weight = Math.min(WEIGHT.most, Math.max(WEIGHT.least, weight * factor));
    growing = null;
    if (onlyNew ? fresh : any() || spare) afterFrame();
    else if (any() || spare) pause();
  }
  function pause(): void {
    stop();
    onlyNew = false;
    const timer = timers.setTimeout(run, PAUSE_MS);
    cancel = () => timers.clearTimeout(timer);
  }
  /** Right after the next frame is drawn, so the step has the time up to the one that follows. */
  function afterFrame(): void {
    if (soon) return;
    stop();
    soon = true;
    let timer: number | null = null;
    const frame = timers.requestAnimationFrame(() => {
      timer = timers.setTimeout(run, 0);
    });
    cancel = () => {
      timers.cancelAnimationFrame(frame);
      if (timer !== null) timers.clearTimeout(timer);
    };
  }
  /** The nearest sheet, first on the side that the reader scrolls to. */
  function nextOf(
    sheets: readonly number[],
    view: ReadonlySet<number>,
  ): number | undefined {
    const [first, last] = [Math.min(...view), Math.max(...view)];
    const away = (index: number): number => {
      const below = index > last;
      return (
        (below ? index - last : first - index) + (below === down ? 0 : 0.5)
      );
    };
    return [...sheets].sort((left, right) => away(left) - away(right))[0];
  }
  /** The steps after a scroll. Those that a reader asked for already are not taken back. */
  function follow(by: ScrolledBy): void {
    if (by === "reader") {
      onlyNew = false;
      if (any()) afterFrame();
      else if (spare) pause();
    } else if (!soon) {
      if (fresh) {
        onlyNew = true;
        afterFrame();
      } else if ((any() || spare) && cancel === null) pause();
    }
  }
  function done(): void {
    waiting = NONE;
    missing = false;
    owed = false;
    fresh = false;
    spare = false;
    unfinished.clear();
    stop();
  }
  return {
    any,
    split({ before, built, now, near, inView, scrolled }) {
      const painted = new Set<number>();
      const left = new Set<number>();
      /** Sheets that need work: near the view but not in it, and far from it. */
      const close: number[] = [];
      const far: number[] = [];
      let view: ReadonlySet<number> | undefined;
      const { around, all } = reachOf(now, near);
      for (const index of [...near, ...around]) {
        const page = now.page(index);
        // The view can name a sheet that the document has no more.
        if (!page) continue;
        const was = before.pageById(page.id);
        const current = was !== undefined && built.has(was.index);
        if (current && was.record === page.record) {
          painted.add(index);
          continue;
        }
        const stands = current || (was !== undefined && waiting.has(was.index));
        const still = stands && was!.index === index && was!.top === page.top;
        if (!near.has(index)) {
          if (still) left.add(index);
          if (!still || unfinished.has(page.id)) far.push(index);
          continue;
        }
        view ??= inView() ?? near;
        // A sheet at another place is painted, so that no old one stands in the way.
        if (view.has(index) || (stands && !still)) painted.add(index);
        else {
          close.push(index);
          if (still) left.add(index);
        }
      }
      if (view) {
        const top = Math.min(...view);
        if (top !== firstInView) down = top > firstInView;
        firstInView = top;
      }
      const idOf = (index: number): string => now.page(index)!.id;
      const standing = new Set([...left].map(idOf));
      for (const id of unfinished) if (!standing.has(id)) unfinished.delete(id);
      const isNew = (index: number): boolean =>
        !left.has(index) || unfinished.has(idOf(index));
      const turn = onlyNew ? close.filter(isNew) : close;
      let next: number | undefined;
      if (step) {
        if (turn.length > 0) next = nextOf(turn, view ?? near);
        else if (all && !onlyNew) next = far[0];
      }
      const rest = close.filter((index) => index !== next);
      missing = rest.some((index) => !left.has(index));
      owed = rest.some((index) => left.has(index));
      fresh = rest.some(isNew);
      spare = all && far.some((index) => index !== next);
      if (next !== undefined) left.delete(next);
      growing = next ?? null;
      growingId = next === undefined ? "" : idOf(next);
      waiting = left;
      nearby = near;
      if (!step) {
        if (!any() && !spare) stop();
        else if (scrolled) follow(scrolled);
        // A sheet that a scroll of the caret made new goes on growing between the keys.
        else if (!(soon && onlyNew && fresh)) pause();
      }
      return {
        painted,
        waiting: left,
        ...(next === undefined ? {} : { growing: { index: next, weight } }),
      };
    },
    left(pages, ms) {
      waiting = pages;
      builtMs = ms;
      owed = [...pages].some((index) => nearby.has(index));
      if (growing !== null) {
        // Only a sheet that is new to the page takes more than one step.
        if (!pages.has(growing)) unfinished.delete(growingId);
        else {
          unfinished.add(growingId);
          if (nearby.has(growing)) fresh = true;
          else spare = true;
        }
      }
      if (!any() && !spare) stop();
    },
    scrolled: follow,
    done,
    destroy: done,
  };
}
