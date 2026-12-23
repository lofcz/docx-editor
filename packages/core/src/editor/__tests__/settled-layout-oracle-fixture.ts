// A random editing session, checked against the same document laid out from nothing.
//
// Actions run on a mounted surface, as a person's would. After an action the surface settles: no
// timer, frame, or background pass is left. Then its pages, carets, and painted sheets must equal
// those of a second surface over a deep copy of the package. The copy shares no object with the
// live document, so no memo that is keyed by a node can agree with itself. A sheet out of view keeps
// what it showed until the reader scrolls (`surface-waiting-sheets.ts`), so the reader scrolls a little
// before the sheets are compared.
//
// The published layout right after the action is read too. A page that settling then changes was
// shown wrong in the meantime, and the oracle counts it.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { openTreeSessionViewFromPackage } from '../../binding/tree-session.ts';
import type { TextMeasurer } from '../../layout/text-measurer.ts';
import { createFixedMeasurer } from '../../layout/fixed-measurer.ts';
import type { SemanticPosition } from '../../layout/semantic-interaction.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import { mountPaginatedSurface, type PaginatedSurface } from '../paginated-surface.ts';
import type { PaginatedSurfaceRuntimeOptions } from '../surface-runtime-options.ts';
import { completeProgressiveOpen } from '../surface-progressive-open.ts';
import { LEFT_OUT, publishedReader, type PublishedReader } from './published-layout-reader.ts';

/** Deterministic numbers in [0, 1): the same seed gives the same session. */
export function randomNumbers(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** Advances differ by character, so a line that breaks at a wrong place has a wrong width. */
function variedMeasurer(): TextMeasurer {
  const fixed = createFixedMeasurer();
  return {
    lineMetrics: fixed.lineMetrics,
    measure(text, style) {
      let share = 0;
      for (let i = 0; i < text.length; i += 1) share += 0.7 + (text.charCodeAt(i) % 7) / 10;
      return text.length === 0 ? 0 : (fixed.measure(text, style) * share) / text.length;
    },
  };
}

/**
 * Timers and frames of the page, run without their delay and counted: when one runs, the clock of the
 * page stands where its delay ends. The surface has passes that start only after an idle time; with
 * this, "settled" is a fact and not a wait.
 */
export function pendingWork() {
  const host = globalThis as unknown as Record<string, (...args: never[]) => unknown>;
  const native = {
    setTimeout: host.setTimeout!.bind(globalThis),
    clearTimeout: host.clearTimeout!.bind(globalThis),
    requestAnimationFrame: host.requestAnimationFrame!.bind(globalThis),
    cancelAnimationFrame: host.cancelAnimationFrame!.bind(globalThis),
  } as unknown as Record<string, (...args: unknown[]) => unknown>;
  const pending = new Set<unknown>();
  const clock = performance.now.bind(performance);
  let skipped = 0;
  const now = (): number => clock() + skipped;
  Object.defineProperty(performance, 'now', { configurable: true, value: now });
  const start = (run: (time: number) => void, delay = 0): unknown => {
    const due = now() + delay;
    const handle = native.setTimeout!(() => {
      pending.delete(handle);
      skipped += Math.max(0, due - now());
      run(now());
    }, 0);
    pending.add(handle);
    return handle;
  };
  const stop = (handle: unknown): void => {
    pending.delete(handle);
    native.clearTimeout!(handle);
  };
  const replaced = {
    setTimeout: start,
    clearTimeout: stop,
    requestAnimationFrame: start,
    cancelAnimationFrame: stop,
  };
  Object.assign(host, replaced);
  return {
    count: () => pending.size,
    turn: () => new Promise<void>((resolve) => void native.setTimeout!(resolve, 0)),
    restore: () => {
      Object.assign(host, native);
      Object.defineProperty(performance, 'now', { configurable: true, value: clock });
    },
  };
}

export interface Mounted {
  readonly surface: PaginatedSurface;
  readonly container: HTMLElement;
  dispose(): void;
}

const VIEW_HEIGHT = 900;
/** Far more turns than any pass of the test documents takes: more than this is a loop. */
const MAX_TURNS = 5000;

function mounted(bytes: Uint8Array, options: PaginatedSurfaceRuntimeOptions): Mounted {
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  Object.defineProperty(scroller, 'clientHeight', { configurable: true, value: VIEW_HEIGHT });
  const container = document.createElement('div');
  scroller.append(container);
  document.body.append(scroller);
  const opened = mountPaginatedSurface(container, bytes, options);
  if (!opened.ok) {
    scroller.remove();
    throw new Error(`The document did not open: ${opened.reason} ${opened.detail ?? ''}`);
  }
  return {
    surface: opened.surface,
    container,
    dispose() {
      opened.surface.destroy();
      scroller.remove();
    },
  };
}

export type OracleAction =
  | { readonly kind: 'type' | 'paste'; readonly at: SemanticPosition; readonly text: string }
  | {
      readonly kind: 'backspace' | 'delete' | 'split' | 'lineBreak' | 'tab';
      readonly at: SemanticPosition;
    }
  | {
      readonly kind: 'removeRange' | 'bold';
      readonly at: SemanticPosition;
      readonly to: SemanticPosition;
    }
  | { readonly kind: 'undo' | 'redo' };

function apply(surface: PaginatedSurface, action: OracleAction): void {
  if ('at' in action) {
    const head = 'to' in action ? action.to : action.at;
    surface.setSelection({ anchor: action.at, head }, { flushPendingInput: true });
  }
  switch (action.kind) {
    case 'type':
      return surface.type(action.text);
    case 'paste':
      return surface.insertPlainText(action.text);
    case 'backspace':
      return surface.deleteBackward();
    case 'delete':
      return surface.deleteForward();
    case 'split':
      return surface.splitParagraph();
    case 'lineBreak':
      return surface.insertLineBreak();
    case 'tab':
      return surface.insertTab();
    case 'removeRange':
      return void surface.deleteSelection();
    case 'bold':
      return void surface.toggleRunProperty('b');
    case 'undo':
      return surface.undo();
    case 'redo':
      return surface.redo();
  }
}

function lengthOf(surface: PaginatedSurface, paragraphId: string): number {
  return paragraphTextOf(surface.session.part(), paragraphId)?.length ?? 0;
}

const WORDS = ['a', 'word', 'and', 'longer', 'paragraphs', 'here,', 'it.', 'Reading'];

/** Keys, corrections, and commands in about the shares of someone writing a text. */
function nextAction(
  random: () => number,
  surface: PaginatedSurface,
  last: SemanticPosition | null
): OracleAction {
  const ids = surface.session.paragraphIds();
  const pick = (limit: number) => Math.floor(random() * limit);
  // Most keys follow the key before them; the rest go somewhere else in the document.
  const stays = last && ids.includes(last.paragraphId) && random() < 0.6;
  const paragraphId = stays ? last.paragraphId : ids[pick(ids.length)]!;
  const length = lengthOf(surface, paragraphId);
  const offset = stays ? Math.min(last.offset, length) : pick(length + 1);
  const at = { paragraphId, offset };
  const roll = random();
  if (roll < 0.4) return { kind: 'type', at, text: 'abcdefg hij.k'[pick(13)]! };
  if (roll < 0.5) return { kind: 'type', at, text: ` ${WORDS[pick(WORDS.length)]}` };
  if (roll < 0.62) return { kind: 'backspace', at };
  if (roll < 0.67) return { kind: 'delete', at };
  if (roll < 0.73) return { kind: 'split', at };
  if (roll < 0.76) return { kind: 'lineBreak', at };
  if (roll < 0.78) return { kind: 'tab', at };
  if (roll < 0.83) {
    const text = Array.from({ length: 5 + pick(60) }, () => WORDS[pick(WORDS.length)]).join(' ');
    return { kind: 'paste', at, text };
  }
  if (roll < 0.94) {
    const to = { paragraphId, offset: Math.min(length, offset + 1 + pick(30)) };
    return { kind: roll < 0.88 ? 'removeRange' : 'bold', at, to };
  }
  return { kind: roll < 0.98 ? 'undo' : 'redo' };
}

/**
 * Properties in name order: an engine may build equal records in another order. Numbers count to a
 * millionth of a point: a part that stays was added up at another height on its page.
 */
const ordered = (_: string, value: unknown): unknown => {
  if (typeof value === 'number') return Math.round(value * 1e6) / 1e6;
  return value && typeof value === 'object' && !Array.isArray(value)
    ? Object.fromEntries(Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1)))
    : value;
};

const pageText = (reader: PublishedReader, position: number): string =>
  JSON.stringify(reader.page(position), ordered);

/** The first place where two texts differ, with what is around it. */
function difference(live: string, fresh: string): string {
  let at = 0;
  while (at < live.length && live[at] === fresh[at]) at += 1;
  const near = (text: string) => text.slice(Math.max(0, at - 120), at + 120);
  return `at ${at}:\n  live  …${near(live)}\n  fresh …${near(fresh)}`;
}

/** What differs between two layouts of the same document, or null. */
export function layoutDifference(
  live: PublishedReader,
  fresh: PublishedReader,
  carets: readonly SemanticPosition[]
): string | null {
  for (let page = 0; page < Math.min(live.pageCount, fresh.pageCount); page += 1) {
    const [a, b] = [pageText(live, page), pageText(fresh, page)];
    if (a !== b) return `page ${page} ${difference(a, b)}`;
  }
  if (live.pageCount !== fresh.pageCount)
    return `${live.pageCount} pages, and ${fresh.pageCount} from nothing`;
  for (const position of carets) {
    const [a, b] = [live.caret(position), fresh.caret(position)].map((c) =>
      JSON.stringify(c, ordered)
    );
    if (a !== b) return `the caret at ${JSON.stringify(position)}: ${a}, and ${b} from nothing`;
  }
  return null;
}

/** The painted sheets of both surfaces: the pages that both paint must look the same. */
function paintDifference(live: PublishedReader, fresh: PublishedReader): string | null {
  for (let page = 0; page < live.pageCount; page += 1) {
    const [a, b] = [live.paint(page), fresh.paint(page)];
    if (a !== null && b !== null && a !== b) return `the paint of page ${page} ${difference(a, b)}`;
  }
  return null;
}

const leftOut = ({ container }: Mounted): HTMLElement[] => [
  ...container.querySelectorAll<HTMLElement>(`.docx-page[${LEFT_OUT}]`),
];

/** A sheet in view that the browser leaves out, which the reader would see empty, or null. */
function leftOutInView(surface: Mounted): string | null {
  const top = topOf(surface);
  for (const sheet of leftOut(surface)) {
    const start = Number.parseFloat(sheet.style.top);
    const end = start + Number.parseFloat(sheet.style.height);
    if (start < top + VIEW_HEIGHT && end > top)
      return `page ${sheet.dataset.pageIndex} is in view, and the browser leaves it out`;
  }
  return null;
}

export interface OracleReport {
  /** Actions that changed the document. */
  readonly edits: number;
  readonly pages: number;
  /** Pages compared as painted sheets. */
  readonly painted: number;
  /** Pages that were shown one way after an action and another way once settled. */
  readonly correctedPages: number;
  /** The first difference from a layout made from nothing, with the actions that led to it. */
  readonly failure: string | null;
}

export interface OracleOptions {
  readonly seed: number;
  readonly steps: number;
  /** Compare with a layout from nothing after every this many actions. The last always is. */
  readonly compareEvery?: number;
  readonly surface?: PaginatedSurfaceRuntimeOptions;
}

const defaultOptions = (): PaginatedSurfaceRuntimeOptions => ({
  scale: 1,
  author: 'Oracle',
  measurer: variedMeasurer(),
  producer: 'oracle',
});

/** A surface over `bytes`, set up as the oracle's own. */
export const mountedForOracle = (bytes: Uint8Array): Mounted => mounted(bytes, defaultOptions());

/** Finish everything the surface still has to do: its opening, its passes, its paints. */
export async function settled(
  { surface, container }: Mounted,
  work: ReturnType<typeof pendingWork>
): Promise<void> {
  completeProgressiveOpen(surface);
  surface.layout();
  let turns = 0;
  for (let quiet = 0; quiet < 3; turns += 1) {
    if (turns > MAX_TURNS) throw new Error(`The surface still has work after ${MAX_TURNS} turns`);
    await work.turn();
    const busy = work.count() > 0 || container.hasAttribute('data-docx-layout-pending');
    quiet = busy ? 0 : quiet + 1;
  }
}

/** The reader moves the view by a pixel. What is painted then has to be right on every sheet. */
function scroll(surface: Mounted): void {
  goTo(surface, topOf(surface) + 1);
}

const topOf = ({ container }: Mounted): number => container.parentElement!.scrollTop;

function goTo({ container }: Mounted, top: number): void {
  const scroller = container.parentElement!;
  scroller.scrollTop = top;
  scroller.dispatchEvent(new Event('scroll'));
}

export async function runLayoutOracle(
  bytes: Uint8Array,
  { seed, steps, compareEvery = 1, surface: surfaceOptions = {} }: OracleOptions
): Promise<OracleReport> {
  const random = randomNumbers(seed);
  const work = pendingWork();
  const options = (): PaginatedSurfaceRuntimeOptions => ({
    ...defaultOptions(),
    ...surfaceOptions,
  });
  const settle = (surface: Mounted) => settled(surface, work);
  const live = mounted(bytes, options());
  const read = (from: Mounted) => publishedReader(from.surface, from.container);
  const script: OracleAction[] = [];
  let edits = 0;
  let correctedPages = 0;
  let painted = 0;
  let failure: string | null = null;
  try {
    await settle(live);
    let last: SemanticPosition | null = null;
    for (let step = 0; step < steps && !failure; step += 1) {
      const action = nextAction(random, live.surface, last);
      script.push(action);
      const before = live.surface.session.packageRevision();
      apply(live.surface, action);
      live.surface.flushPendingInput();
      last = live.surface.state().selection.head;
      if (live.surface.session.packageRevision() !== before) edits += 1;
      const shown = read(live);
      const shownPages = Array.from({ length: shown.pageCount }, (_, page) =>
        pageText(shown, page)
      );
      await settle(live);
      const final = read(live);
      for (let page = 0; page < Math.max(shown.pageCount, final.pageCount); page += 1)
        if (page >= final.pageCount || shownPages[page] !== pageText(final, page))
          correctedPages += 1;
      if (step % compareEvery !== 0 && step !== steps - 1) continue;

      // As a save does: a reference (REF, ECMA-376 Part 1, 17.16.5.51) follows its target only while
      // the document is open, so its result has to be written before another surface reads it.
      live.surface.refreshRefFieldResults();
      await settle(live);
      scroll(live);
      await settle(live);
      const saved = read(live);
      const copy = structuredClone(live.surface.session.currentPackage());
      const fresh = mounted(new Uint8Array(), {
        ...options(),
        openedSession: openTreeSessionViewFromPackage({ ok: true, package: copy }),
      });
      try {
        // The caret shows in the page: an active control paints its frame.
        fresh.surface.setSelection(live.surface.state().selection);
        await settle(fresh);
        scroll(fresh);
        await settle(fresh);
        const reference = read(fresh);
        const ids = live.surface.session.paragraphIds();
        const carets = [
          last,
          ...Array.from({ length: 12 }, () => {
            const paragraphId = ids[Math.floor(random() * ids.length)]!;
            const length = lengthOf(live.surface, paragraphId);
            return { paragraphId, offset: Math.floor(random() * (length + 1)) };
          }),
        ];
        failure =
          layoutDifference(saved, reference, carets) ??
          paintDifference(saved, reference) ??
          leftOutInView(live);
        // A sheet that was left out can show an older page. It has to be right when the reader comes.
        const farthest = leftOut(live).at(-1);
        if (!failure && farthest) {
          const back = topOf(live);
          for (const surface of [live, fresh]) {
            goTo(surface, Number.parseFloat(farthest.style.top));
            await settle(surface);
          }
          failure = paintDifference(read(live), read(fresh)) ?? leftOutInView(live);
          goTo(live, back);
          await settle(live);
        }
        for (let page = 0; page < saved.pageCount; page += 1)
          if (saved.paint(page) !== null && reference.paint(page) !== null) painted += 1;
        if (failure)
          failure = `seed ${seed}, step ${step}: ${failure}\nactions: ${JSON.stringify(script)}`;
      } finally {
        fresh.dispose();
      }
    }
    return { edits, pages: read(live).pageCount, painted, correctedPages, failure };
  } finally {
    live.dispose();
    work.restore();
  }
}
