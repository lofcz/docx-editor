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
// reader who scrolls: what comes into view is built then, and the sheets beside it are left.
//
// A finished sheet that the view leaves rests: it stays in the page, and nobody paints it. A jump
// back finds it there and paints nothing: the sheets around it follow in a step after the frame
// that shows it. The sheets that were near the view last rest, up to a bound. Those that a scroll
// leaves no room for go in the step after its frame.
//
// While the writer rests, the sheets that are missing under that bound are built in the same steps,
// the nearest first, and stale ones are brought up to date. Then a first jump finds its sheet as
// well. A key ends that until the next rest. A sheet that shows its page as it was before the last
// change stays so: an undo finds it whole.
//
// For each key the browser goes through everything that it has painted. So the paint of a key makes
// it leave out what is in the resting sheets, and it has to paint such a sheet anew when the reader
// goes there. That happens once: after the first scroll the others are shown, one after each frame.

import type { PageView, SheetRecord } from '../layout/flow/layout-reader.ts';
import type { LayoutPages } from '../layout/flow/view/layout-pages.ts';
import { sheetWeight, type GrowingSheet } from '../output/semantic-paint-sheets.ts';
import type { HostTimers } from './host-realm.ts';
import { sheetAhead } from './sheet-ahead.ts';
import type { WriterRest } from './writer-rest.ts';

/** How long a step builds. The browser then needs about as long to show it. */
const BUILD_MS = 4;
/**
 * Blocks of a step, by the weight that paint gives them: at first, at least and at most. The first
 * step takes a whole sheet, because each one costs a frame beside what it builds. It is timed, and a
 * slow computer then takes less.
 */
const WEIGHT = { first: 250, least: 20, most: 4000 };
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
  /** Those of them that the browser leaves out. */
  readonly leftOut: ReadonlySet<number>;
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
  /** Every page of `now` is laid out as the document is. */
  readonly settled: boolean;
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
  /** Every sheet near the view is up to date again. `goesOn`: others can be built at rest. */
  done(goesOn: boolean): void;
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
  readonly rest: Pick<WriterRest, 'whenAtRest'>;
  /** Whether keys wait in the browser. */
  inputPending(): boolean;
  /** What the sheet at an index shows after the last paint, when it is finished. */
  shown(index: number): SheetRecord | undefined;
  /** Makes the browser paint a sheet that it leaves out. */
  show(index: number): void;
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
  /** More sheets stay than there is room for. The next step takes the surplus away. */
  let crowded = false;
  /** Ids of the sheets that show a part of their blocks. */
  const unfinished = new Set<string>();
  /** Ids of the sheets that stand behind their new text until the view leaves. */
  const hidden = new Set<string>();
  /** The reader scrolled since the last key, so stale sheets are brought up to date as well. */
  let readerMoved = false;
  /** Something is stale or missing that only the rest of the writer builds. */
  let restBuilds = false;
  /** Ids of the unfinished sheets away from the view: the rest finishes them. */
  let away: ReadonlySet<string> = new Set();
  /** Ids of the resting sheets that the browser leaves out. */
  const leftOut = new Set<string>();
  /** The pages of those that show them as they are, the nearest first. */
  let toShow: readonly PageView[] = [];
  /** The writer rests, so the next step also builds what nobody waits for. */
  let atRest = false;
  /** The document as it was laid out last, and before its last change. */
  let laidOut: LayoutPages | null = null;
  let earlier: LayoutPages | null = null;
  let cancelRest: (() => void) | null = null;
  let cancel: (() => void) | null = null;
  /** Set while the paint of a step runs. */
  let step = false;
  let growing: { readonly index: number; readonly id: string } | null = null;
  let weight = WEIGHT.first;
  let builtMs = 0;

  const any = (): boolean => missing || crowded || owed.length > 0 || (step && restBuilds);
  const stop = (): void => {
    cancel?.();
    cancel = null;
  };
  /**
   * Goes on right after the next frame is drawn while a sheet in view shows a part, or the reader
   * scrolls to one that is missing or stale. After a key nobody looks beside the view: that can rest.
   */
  function goOn(): void {
    if (viewNeedsMore() || (readerMoved && toShow.length > 0)) return afterFrame();
    stop();
    atRest = false;
    if (!restBuilds) return;
    cancelRest ??= deps.rest.whenAtRest(() => {
      cancelRest = null;
      atRest = restBuilds;
      if (atRest) afterFrame();
    });
  }
  function viewNeedsMore(): boolean {
    const isOpen = [...unfinished].some((id) => !away.has(id));
    return around || crowded || isOpen || (readerMoved && (missing || owed.length > 0));
  }
  function afterFrame(): void {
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
    const [nearest, ...others] = toShow;
    if (nearest && readerMoved && !viewNeedsMore()) {
      deps.show(nearest.index);
      leftOut.delete(nearest.id);
      toShow = others;
      return goOn();
    }
    const began = deps.now();
    builtMs = 0;
    // Also when the surface finds nothing to paint, or the steps would never end.
    around = false;
    step = true;
    try {
      deps.paint();
    } finally {
      step = false;
      atRest = false;
    }
    // Every step also reads the view and places the selection. A slow computer gets longer steps,
    // so that it does not spend its time on that.
    const besides = deps.now() - began - builtMs;
    const goal = Math.max(BUILD_MS, besides) / Math.max(builtMs, 0.1);
    // A step that ended its sheet did less than it was allowed.
    const more = growing !== null && unfinished.has(growing.id);
    const factor = Math.min(more ? 1.5 : 1, Math.max(0.5, goal));
    weight = Math.min(WEIGHT.most, Math.max(WEIGHT.least, weight * factor));
    growing = null;
    goOn();
  }
  /** The sheets away from the view that stay: the latest ones that there is room for. */
  function restingOf({
    before,
    built,
    now,
    near,
    scrolled,
  }: Pick<SplitInput, 'before' | 'built' | 'now' | 'near' | 'scrolled'>): {
    readonly resting: Set<number>;
    /** Those that show a part, the latest first: the view left them, or the rest has begun them. */
    readonly begun: readonly number[];
    /** The weight that can still stay beside these sheets and the near ones. */
    readonly room: number;
    readonly width: number;
  } {
    const resting = new Set<number>();
    const begun: number[] = [];
    let room = KEPT_WEIGHT;
    let width = 0;
    // The reader waits for the sheet that comes into view, not for others to go.
    const canExceed = scrolled !== null && !step;
    crowded = false;
    // The first paint, and each one that leaves nothing for later, builds sheets without a word here.
    for (const index of built) {
      const id = before.page(index)?.id;
      if (id !== undefined && !recent.has(id)) recent.add(id);
    }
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
      const stands = was && (built.has(was.index) || waiting.has(was.index));
      const weighs = page ? sheetWeight(page.record) : 0;
      if (
        stands &&
        (weighs <= room || canExceed) &&
        was.index === page?.index &&
        was.top === page.top &&
        // A sheet in landscape must not widen the page around portrait ones.
        page.record.box.width <= width
      ) {
        if (unfinished.has(id)) begun.push(page.index);
        else resting.add(page.index);
        crowded ||= weighs > room;
        room -= weighs;
      } else recent.delete(id);
    }
    return { resting, begun, room, width };
  }
  /** Whether a finished sheet can stay as it is: it shows its page, or what an undo brings back. */
  function canStay({ index, record }: PageView): boolean {
    const shown = deps.shown(index);
    return shown !== undefined && (shown === record || shown === earlier?.page(index)?.record);
  }
  /** A sheet that nobody saw yet stays as long as there is room beside the ones that were seen. */
  function keepAhead(id: string): void {
    const seen = [...recent];
    recent.clear();
    for (const each of [id, ...seen]) recent.add(each);
  }
  function done(goesOn: boolean): void {
    waiting = NONE;
    brought = new Map();
    owed = [];
    missing = false;
    around = false;
    crowded = false;
    away = new Set();
    laidOut = null;
    earlier = null;
    unfinished.clear();
    hidden.clear();
    recent.clear();
    leftOut.clear();
    toShow = [];
    // A step that ends here has found that no sheet can wait. The next paint starts anew.
    restBuilds = goesOn && !step;
    goOn();
  }
  return {
    any,
    partial: () => [...brought.keys()].some((index) => waiting.has(index)),
    split({ before, built, now, near, inView, scrolled, down, leaves, settled }) {
      const { resting, begun, room, width } = restingOf({ before, built, now, near, scrolled });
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
      const idOf = (index: number): string => now.page(index)!.id;
      for (const index of begun) {
        left.add(index);
        standing.add(idOf(index));
      }
      for (const id of unfinished) if (!standing.has(id)) unfinished.delete(id);
      if (settled && now !== laidOut) [earlier, laidOut] = [laidOut, now];
      const far = !settled
        ? undefined
        : (begun[0] ?? sheetAhead({ now, near, resting, room, width, down, canStay }));
      const isStale = (index: number): boolean => !canStay(now.page(index)!);
      hidden.clear();
      for (const index of behind) hidden.add(idOf(index));
      let next: number | undefined;
      if (step) {
        const due = [...left].filter(
          (index) =>
            near.has(index) &&
            (readerMoved || unfinished.has(idOf(index)) || (atRest && isStale(index)))
        );
        // First the sheet that the reader scrolls to.
        const order = [...due, ...absent].sort((left, right) =>
          down ? right - left : left - right
        );
        next = open[0] ?? order[0] ?? (atRest ? far : undefined);
      }
      if (next !== undefined) {
        left.delete(next);
        resting.delete(next);
      }
      // Neither a step nor a reader who scrolls: the document changed, and more keys can follow.
      const writes = !step && scrolled !== 'reader';
      const out = [...resting]
        .map((index) => now.page(index)!)
        .filter(({ id }) => writes || leftOut.has(id));
      leftOut.clear();
      for (const { id } of out) leftOut.add(id);
      const fromView = ({ index }: PageView): number =>
        Math.min(...[...near].map((other) => Math.abs(index - other)));
      toShow = out
        .filter(({ index, record }) => deps.shown(index) === record)
        .sort((left, right) => fromView(left) - fromView(right));
      away = new Set([...begun, ...(next !== undefined && next === far ? [far] : [])].map(idOf));
      growing = next === undefined ? null : { index: next, id: idOf(next) };
      waiting = new Set([...left, ...resting]);
      nearby = near;
      brought = seen;
      owed = [...left].filter((index) => near.has(index));
      missing = absent.some((index) => index !== next);
      restBuilds = missing || (settled && (far !== undefined || owed.some(isStale)));
      if (!step) readerMoved = scrolled === 'reader';
      return {
        painted,
        waiting: left,
        behind,
        resting,
        leftOut: new Set(out.map(({ index }) => index)),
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
        if (away.has(growing.id) && !recent.has(growing.id)) keepAhead(growing.id);
      }
      // Only now is it known whether a sheet in view shows a part. A step goes on by itself.
      if (!step) goOn();
    },
    scrolled(by, isAround = false) {
      if (by === 'reader') readerMoved = true;
      around ||= isAround;
      goOn();
    },
    done,
    destroy() {
      done(false);
      cancelRest?.();
      cancelRest = null;
    },
  };
}
