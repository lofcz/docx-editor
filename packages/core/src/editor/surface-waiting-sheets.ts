// Sheets out of view are not painted for a key, and new ones are built in steps.
//
// The surface keeps a sheet beside the view built, so that a scroll meets text. An Enter often
// moves a line to the next sheet and moves all of its blocks, and nobody sees that sheet. Such a
// sheet keeps what it showed. It is stale until the reader scrolls, and then it is brought up to
// date before it comes into view. No key and no clock paints it.
//
// Building a sheet takes longer than a frame. One that comes near the view takes on a few blocks
// after each frame. Of a sheet that comes into view, what is in view is painted at once, and the rest
// follows in the same steps. To the surface a sheet that is stale, or not finished, counts as one
// that is not built, unless it is in view.
//
// The surface scrolls by itself when an Enter pushes the caret out of view. That is a key and not a
// reader who scrolls: a new sheet is built then, but a stale one stays.
//
// A finished sheet that the view leaves rests: it stays in the page, nobody paints it, and the
// browser leaves out what is in it. A jump back finds it there and paints nothing: the sheets around
// it follow in a step after the frame that shows it. The sheets that were near the view
// last rest, up to a bound. The browser still carries them along for each frame, so they are for a
// reader who looks around: a typed letter lets them go, one after each frame.

import type { SheetRecord } from '../layout/flow/layout-reader.ts';
import type { LayoutPages } from '../layout/flow/view/layout-pages.ts';
import { sheetWeight, type GrowingSheet } from '../output/semantic-paint-sheets.ts';
import type { HostTimers } from './host-realm.ts';

/** How long a step builds. The browser then needs about as long to show it. */
const BUILD_MS = 4;
/** Blocks of a step, by the weight that paint gives them: at first, at least and at most. */
const WEIGHT = { first: 60, least: 20, most: 4000 };
/** What stays in the page, in the same measure: at most twelve sheets, or about 2,700 elements. */
const KEPT_WEIGHT = 1200;
const NONE: ReadonlySet<number> = new Set();

export interface SheetSplit {
  /** The sheets that this paint brings up to date. */
  readonly painted: ReadonlySet<number>;
  /** The sheets near the view that stay with what they showed. */
  readonly waiting: ReadonlySet<number>;
  /** Those of them in view. The new text of such a sheet shows on another sheet in front of it. */
  readonly behind: ReadonlySet<number>;
  /** The sheets away from the view that stay with what they showed. */
  readonly resting: ReadonlySet<number>;
  /** The sheet that takes on more blocks in this paint. */
  readonly growing?: GrowingSheet;
}

/** The reader moves the view, or the surface does it to show the caret. */
export type ScrolledBy = 'reader' | 'caret';

interface SplitInput {
  /** The pages of the last paint, and the sheets that were up to date after it. */
  readonly before: LayoutPages;
  readonly built: ReadonlySet<number>;
  readonly now: LayoutPages;
  readonly near: ReadonlySet<number>;
  /** The sheets on the screen and those of the selection. Asked only when a sheet changed. */
  inView(): ReadonlySet<number> | undefined;
  /** Who moved the view, or null when something else asked for the paint. */
  readonly scrolled: ScrolledBy | null;
  /** Whether the last scroll went down. */
  readonly down: boolean;
  /** The view goes to the caret as soon as the page of the caret is laid out. */
  readonly leaves: boolean;
}

export interface WaitingSheets {
  /** Whether a sheet near the view is stale, or not built yet. */
  any(): boolean;
  /** Whether a sheet in view shows only a part of its blocks. */
  partial(): boolean;
  /** Which of the sheets `near` the view the next paint can leave for later. */
  split(input: SplitInput): SheetSplit;
  /**
   * What the paint after `split` really left, and how long it built. It paints a sheet that could
   * wait when it must.
   */
  left(pages: ReadonlySet<number>, builtMs: number): void;
  /** The view moves over sheets that are built. `around`: those beside them are still to follow. */
  scrolled(by: ScrolledBy, around?: boolean): void;
  /** The paint wrote a typed letter: the sheets that rest go. */
  typed(): void;
  /** Every sheet near the view is up to date again. */
  done(): void;
  destroy(): void;
}

/** Whether a page has none of the blocks that it had. */
function isReplaced(was: SheetRecord, now: SheetRecord): boolean {
  const ids = new Set(was.fragments.map(({ id }) => id));
  return ids.size > 0 && !now.fragments.some(({ id }) => ids.has(id));
}

export function createWaitingSheets(deps: {
  readonly timers: Pick<
    HostTimers,
    'setTimeout' | 'clearTimeout' | 'requestAnimationFrame' | 'cancelAnimationFrame'
  >;
  now(): number;
  /** Whether keys wait in the browser. */
  inputPending(): boolean;
  /** Paints one step. */
  paint(): void;
}): WaitingSheets {
  const { timers } = deps;
  /** Sheets that stand in the page and are stale, not finished or resting, by index. */
  let waiting = NONE;
  let nearby = NONE;
  /** The sheets in view that the last paint had to bring up to date: their ids by index. */
  let brought: ReadonlyMap<number, string> = new Map();
  /** Those of them that are near the view. */
  let owed: readonly number[] = [];
  /** Ids of the sheets that were near the view, the latest last. */
  const recent = new Set<string>();
  /** A sheet near the view is not built at all. */
  let missing = false;
  /** The view shows sheets that stood, and no paint has looked at those around them yet. */
  let around = false;
  /** Ids of the sheets that show a part of their blocks. */
  const unfinished = new Set<string>();
  /** Ids of the sheets that stand behind their new text until the view leaves. */
  const hidden = new Set<string>();
  /** The reader scrolled since the last key, so stale sheets are brought up to date as well. */
  let readerMoved = false;
  /** Letters were typed since the reader scrolled, so the sheets that rest go. */
  let lettingGo = false;
  let cancel: (() => void) | null = null;
  /** Set while the paint of a step runs. */
  let step = false;
  let growing: { readonly index: number; readonly id: string } | null = null;
  let weight = WEIGHT.first;
  let builtMs = 0;

  const any = (): boolean => missing || owed.length > 0;
  const stop = (): void => {
    cancel?.();
    cancel = null;
  };
  const readerScrolled = (): void => {
    readerMoved = true;
    lettingGo = false;
  };
  /** Goes on right after the next frame is drawn, while a sheet has to be built, or to go. */
  function goOn(): void {
    const toGo = lettingGo && waiting.size > owed.length;
    const toBuild = missing || unfinished.size > 0 || (readerMoved && owed.length > 0);
    if (!around && !toBuild && !toGo) return stop();
    if (cancel) return;
    let timer: number | null = null;
    const frame = timers.requestAnimationFrame(() => {
      timer = timers.setTimeout(run, 0);
    });
    cancel = () => {
      timers.cancelAnimationFrame(frame);
      if (timer !== null) timers.clearTimeout(timer);
    };
  }
  function run(): void {
    cancel = null;
    if (deps.inputPending()) return goOn();
    const began = deps.now();
    builtMs = 0;
    // Also when the surface finds nothing to paint, or the steps would never end.
    around = false;
    step = true;
    try {
      deps.paint();
    } finally {
      step = false;
    }
    // Every step also reads the view and places the selection. A slow computer gets longer steps,
    // so that it does not spend its time on that.
    const others = deps.now() - began - builtMs;
    const goal = Math.max(BUILD_MS, others) / Math.max(builtMs, 0.1);
    // A step that ended its sheet did less than it was allowed.
    const more = growing !== null && unfinished.has(growing.id);
    const factor = Math.min(more ? 1.5 : 1, Math.max(0.5, goal));
    weight = Math.min(WEIGHT.most, Math.max(WEIGHT.least, weight * factor));
    growing = null;
    goOn();
  }
  /** The finished sheets away from the view that stay: the latest ones that there is room for. */
  function restingOf({
    before,
    built,
    now,
    near,
  }: Pick<SplitInput, 'before' | 'built' | 'now' | 'near'>): ReadonlySet<number> {
    const resting = new Set<number>();
    let room = KEPT_WEIGHT;
    let width = 0;
    for (const index of near) {
      const page = now.page(index);
      if (!page) continue;
      room -= sheetWeight(page.record);
      width = Math.max(width, page.record.box.width);
      recent.delete(page.id);
      recent.add(page.id);
    }
    for (const id of [...recent].reverse()) {
      const page = now.pageById(id);
      if (page && near.has(page.index)) continue;
      const was = before.pageById(id);
      const stands = was && !unfinished.has(id) && (built.has(was.index) || waiting.has(was.index));
      if (page) room -= sheetWeight(page.record);
      if (
        stands &&
        room >= 0 &&
        was.index === page?.index &&
        was.top === page.top &&
        // A sheet in landscape must not widen the page around portrait ones.
        page.record.box.width <= width
      )
        resting.add(page.index);
      else recent.delete(id);
    }
    const oldest = [...resting].at(-1);
    if (step && lettingGo && oldest !== undefined) {
      resting.delete(oldest);
      recent.delete(now.page(oldest)!.id);
    }
    return resting;
  }
  function done(): void {
    waiting = NONE;
    brought = new Map();
    owed = [];
    missing = false;
    around = false;
    lettingGo = false;
    unfinished.clear();
    hidden.clear();
    recent.clear();
    stop();
  }
  return {
    any,
    partial: () => [...brought.keys()].some((index) => waiting.has(index)),
    split({ before, built, now, near, inView, scrolled, down, leaves }) {
      const resting = restingOf({ before, built, now, near });
      around = false;
      const painted = new Set<number>();
      const left = new Set<number>();
      const absent: number[] = [];
      /** Sheets in view that show a part, and get more now. */
      const open: number[] = [];
      const seen = new Map<number, string>();
      const behind = new Set<number>();
      const standing = new Set<string>();
      let view: ReadonlySet<number> | undefined;
      for (const index of near) {
        const page = now.page(index);
        // The view can name a sheet that the document has no more.
        if (!page) continue;
        const was = before.pageById(page.id);
        const current = was !== undefined && built.has(was.index);
        const stands = current || (was !== undefined && waiting.has(was.index));
        const partly = unfinished.has(page.id);
        if (current && was.record === page.record && !partly) {
          painted.add(index);
          continue;
        }
        view ??= inView() ?? near;
        const inPlace = was !== undefined && was.index === index && was.top === page.top;
        // A large paste gives the sheet after the caret other text altogether, and then the view
        // leaves. The sheet keeps its text and what a host put there, for an undo or a look back.
        if (
          view.has(index) &&
          leaves &&
          stands &&
          inPlace &&
          !partly &&
          (hidden.has(page.id) || isReplaced(was.record, page.record))
        ) {
          left.add(index);
          behind.add(index);
        } else if (view.has(index)) {
          painted.add(index);
          seen.set(index, page.id);
          if (partly) {
            open.push(index);
            standing.add(page.id);
          }
        } else if (!stands) absent.push(index);
        // A sheet at another place is painted, so that no old one stands in the way.
        else if (!inPlace) painted.add(index);
        else {
          left.add(index);
          standing.add(page.id);
        }
      }
      for (const id of unfinished) if (!standing.has(id)) unfinished.delete(id);
      const idOf = (index: number): string => now.page(index)!.id;
      hidden.clear();
      for (const index of behind) hidden.add(idOf(index));
      let next: number | undefined;
      if (step) {
        const due = [...left].filter((index) => readerMoved || unfinished.has(idOf(index)));
        // First the sheet that the reader scrolls to.
        const order = [...due, ...absent].sort((left, right) =>
          down ? right - left : left - right
        );
        next = open[0] ?? order[0];
      }
      if (next !== undefined) left.delete(next);
      growing = next === undefined ? null : { index: next, id: idOf(next) };
      waiting = new Set([...left, ...resting]);
      nearby = near;
      brought = seen;
      owed = [...left];
      missing = absent.some((index) => index !== next);
      if (!step) {
        readerMoved = false;
        if (scrolled === 'reader') readerScrolled();
      }
      return {
        painted,
        waiting: left,
        behind,
        resting,
        ...(next === undefined ? {} : { growing: { index: next, weight } }),
      };
    },
    left(pages, ms) {
      waiting = pages;
      owed = [...pages].filter((index) => nearby.has(index));
      builtMs = ms;
      for (const [index, id] of brought) {
        if (pages.has(index)) unfinished.add(id);
        else unfinished.delete(id);
      }
      if (growing) {
        if (pages.has(growing.index)) unfinished.add(growing.id);
        else unfinished.delete(growing.id);
      }
      // Only now is it known whether a sheet in view shows a part. A step goes on by itself.
      if (!step) goOn();
    },
    scrolled(by, isAround = false) {
      if (by === 'reader') readerScrolled();
      around ||= isAround;
      goOn();
    },
    typed() {
      lettingGo = true;
      goOn();
    },
    done,
    destroy: done,
  };
}
