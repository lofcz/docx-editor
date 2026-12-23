import type { LayoutPages } from '../layout/flow/view/layout-pages.ts';
import type { PageView } from '../layout/flow/layout-reader.ts';
import { sheetPage } from '../layout/flow/view/page-place.ts';
import {
  paragraphFragmentsOfBlocks,
  type BlockFragmentRecord,
  type PageRecord,
  type ParagraphFragmentRecord,
} from '../layout/semantic-records.ts';
import { sameDataWithin } from './semantic-paint-record-equality.ts';
import { controlLayers } from './semantic-paint-content-controls.ts';

/**
 * One painted page, retained so an unchanged page never has to be rebuilt.
 *
 * Incremental layout keeps the RECORD of an untouched page identical across revisions —
 * same object, by design — so record identity is a complete reuse test: same record, same
 * materialization, same paint parameters means the element in hand is already exactly what
 * this pass would build. Rebuilding every sheet per commit made the browser restyle the
 * whole document on each keystroke, which at several hundred pages cost more than layout
 * and paint together.
 */
export interface RetainedPage {
  /** The sheet and its place when it was painted. */
  readonly view: PageView;
  /** The same sheet as the painters read it (`sheetPage`). */
  readonly record: PageRecord;
  readonly materialized: boolean;
  readonly element: HTMLElement;
  /**
   * The body content layer and its block elements by RECORD, kept so the next pass can
   * repaint the one block that moved instead of the sheet it sits on. Absent on a page
   * that was never materialized.
   */
  readonly content?: HTMLElement;
  readonly blocks?: ReadonlyMap<BlockFragmentRecord, HTMLElement>;
}

/**
 * The entry of a sheet. Its record is always that of its view: an entry that kept an older record
 * would paint old text once the sheet comes into view.
 */
export function retainedPage(
  view: PageView,
  { materialized, element, content, blocks }: Omit<RetainedPage, 'view' | 'record'>,
  /** Less than the page only while a sheet out of view is painted in steps. */
  record = sheetPage(view)
): RetainedPage {
  return {
    view,
    record,
    materialized,
    element,
    ...(content ? { content } : {}),
    ...(blocks ? { blocks } : {}),
  };
}

/** Whether a sheet shows its whole page. A sheet that is painted in steps does not yet. */
export const finished = ({ view, record }: RetainedPage): boolean =>
  record.fragments === view.record.fragments;

interface RetainedPaint {
  readonly scale: number;
  readonly ariaHidden: boolean;
  /** The layout that was painted. */
  readonly layoutPages: LayoutPages;
  /** A zoom or accessibility change rebuilds the materialized pages. */
  readonly parameters: string;
  /** The sheets in the DOM, in order: painted ones, and empty paper around them. */
  readonly pages: readonly RetainedPage[];
  readonly byId: ReadonlyMap<string, RetainedPage>;
  /** A partial discard invalidates lookups until the next complete paint. */
  readonly visible: readonly RetainedPage[] | undefined;
  readonly activeHeaderFooterRId: string | undefined;
  readonly activeHeaderFooterPageIndex: number | undefined;
  /** By page index: sheets left with what they showed, and one that is painted in part. */
  readonly waiting: ReadonlySet<number>;
  /** Sheets that are gone, with the blocks that an unfinished sheet still takes from them. */
  readonly aside: readonly RetainedPage[];
}

export const retainedPaints = new WeakMap<Element, RetainedPaint>();

/**
 * What the next paints can take from the sheets that this one removed: the blocks that a sheet
 * lacks which shows only a part of its page.
 */
export function blocksAside(
  gone: readonly RetainedPage[],
  visible: readonly RetainedPage[]
): readonly RetainedPage[] {
  const lacking = new Set<string>();
  for (const page of visible) {
    if (finished(page)) continue;
    const shown = new Set(page.record.fragments);
    for (const block of page.view.record.fragments) if (!shown.has(block)) lacking.add(block.id);
  }
  if (lacking.size === 0) return [];
  return gone.flatMap((page) => {
    const blocks = new Map(
      [...(page.blocks ?? [])].filter(
        ([block, element]) => lacking.has(block.id) && element.parentElement === page.content
      )
    );
    if (blocks.size === 0) return [];
    // Not the sheet that has the number now.
    const id = page.record.id.startsWith(ASIDE) ? page.record.id : ASIDE + page.record.id;
    return [{ ...page, blocks, record: { ...page.record, id, fragments: [...blocks.keys()] } }];
  });
}

const ASIDE = 'aside:';

const NONE: ReadonlySet<number> = new Set();

const RESTS = 'data-docx-rests';

/** The browser leaves out what is in a sheet that rests (`content-visibility` in the engine sheet). */
export function letSheetRest({ element }: RetainedPage, rests: boolean): void {
  if (element.hasAttribute(RESTS) !== rests) element.toggleAttribute(RESTS);
}

/** The sheets that the last paint really left for a later one. It can paint one that could wait. */
export function waitingPagesOf(root: Element): ReadonlySet<number> {
  return retainedPaints.get(root)?.waiting ?? NONE;
}

/** The sheet that stands at an index in the last paint, or undefined when it is not drawn. */
export function retainedPageAt(root: Element, index: number): RetainedPage | undefined {
  const paint = retainedPaints.get(root);
  const view = paint?.layoutPages.page(index);
  const page = view && paint!.byId.get(view.id);
  return page?.view.index === index && page.element.parentElement === root ? page : undefined;
}

type BlockElements = ReadonlyMap<BlockFragmentRecord, HTMLElement>;

function paragraphHasPicture(paragraph: ParagraphFragmentRecord): boolean {
  return !!paragraph.marker?.picture || paragraph.lines.some((line) => line.drawings?.length);
}

/** A w:drawing (CT_Drawing, ECMA-376 Part 1 §17.3.3.9) needs the new page's image key. */
export function hasPicture(block: BlockFragmentRecord): boolean {
  return block.kind === 'paragraph'
    ? paragraphHasPicture(block)
    : paragraphFragmentsOfBlocks([block], true).some(paragraphHasPicture);
}

function uniqueTargets(pages: readonly PageRecord[]) {
  const targets = new Map<string, { page: PageRecord; block: BlockFragmentRecord } | null>();
  for (const page of pages) {
    for (const block of page.fragments) {
      targets.set(block.id, targets.has(block.id) ? null : { page, block });
    }
  }
  return targets;
}

/** A sheet that opens and ends with the same blocks gave none to another sheet. */
function keepsEnds(
  before: readonly BlockFragmentRecord[],
  after: readonly BlockFragmentRecord[] | undefined
): boolean {
  return (
    before === after ||
    (before.length === after?.length &&
      before[0]?.id === after[0]?.id &&
      before.at(-1)?.id === after.at(-1)?.id)
  );
}

/**
 * A page break can shift a whole sequence of unchanged body blocks.
 * Move only a unique, unchanged fragment with the same tab origin.
 * A w:p (CT_P, ECMA-376 Part 1 §17.3.1.22) beside a changed PAGE field
 * (§17.16.5.44) or picture can still move with its own painted text.
 * The sheet keeps its own header and footer (w:hdr and w:ftr, CT_HdrFtr,
 * ECMA-376 Part 1 §§17.10.4, 17.10.3). Drawings use a per-page image key
 * (w:drawing, CT_Drawing, §17.3.3.9), so keep them out of the pool.
 *
 * Reserve the source before painting either page. Only the original sheet
 * can reuse its remaining blocks. A fresh sheet can take incoming blocks only.
 */
export function movedPageBodies(
  previous: readonly RetainedPage[],
  /** The sheets that this paint fills. */
  next: readonly PageRecord[]
): {
  /** By sheet id. */
  incoming: ReadonlyMap<string, BlockElements>;
  remaining: ReadonlyMap<string, BlockElements>;
} {
  const incoming = new Map<string, Map<BlockFragmentRecord, HTMLElement>>();
  const remaining = new Map<string, Map<BlockFragmentRecord, HTMLElement>>();
  const fragmentsOf = new Map(next.map((page) => [page.id, page.fragments]));
  // A plain key changes no sheet's list of blocks but its own. Index the targets only when a
  // sheet that lost blocks or went away can give some.
  let targets: ReturnType<typeof uniqueTargets> | undefined;
  for (const { record, blocks, content, element } of previous) {
    if (
      !blocks?.size ||
      blocks.size !== record.fragments.length ||
      content?.parentElement !== element ||
      keepsEnds(record.fragments, fragmentsOf.get(record.id))
    )
      continue;
    targets ??= uniqueTargets(next);
    for (const [source, node] of blocks) {
      const match = targets.get(source.id);
      if (!match) continue;
      const { page, block } = match;
      if (
        page.id === record.id ||
        record.contentBox.x - record.box.x !== page.contentBox.x - page.box.x ||
        (source !== block &&
          (source.kind !== 'paragraph' || !sameDataWithin(source, block, 2000))) ||
        hasPicture(source)
      )
        continue;
      targets.delete(source.id);
      let kept = remaining.get(record.id);
      if (!kept) remaining.set(record.id, (kept = new Map(blocks)));
      kept.delete(source);
      let received = incoming.get(page.id);
      if (!received) incoming.set(page.id, (received = new Map()));
      received.set(block, node);
    }
  }
  return { incoming, remaining };
}

// Only membership fixed by paint belongs here. Caret and hover state can
// change values on these elements without adding or removing targets.
// ECMA-376 Part 1: w:fldChar (CT_FldChar, §17.16.18), w:fldSimple
// (CT_SimpleField, §17.16.19), w:ffData (CT_FFData, §17.16.17),
// txbx (CT_TextboxInfo, §20.4.2.37), w:sdt (CT_SdtBlock, §17.5.2.29).
const selectors = {
  field: '.docx-field-atom',
  form: '[data-field-atom="form"][data-start]',
  textbox: '.docx-drawing-textbox',
  toc: '.docx-content-control-chrome[data-docx-toc]',
} as const;
type Target = keyof typeof selectors;

type Matches = Partial<Record<Target, readonly HTMLElement[]>> & {
  fieldParagraphs?: ReadonlySet<string>;
};
const matches = new WeakMap<RetainedPage, Matches>();

// Only rule out absent targets. A w:drawing (CT_Drawing, ECMA-376
// Part 1 §17.3.3.9) can hold a text box with its own fields. Notes have
// separate stories and separators. Keep the DOM query for both cases.
function initialMatches(page: PageRecord): Matches {
  if (page.footnotes || page.endnotes) return {};
  const fieldParagraphs = new Set<string>();
  let forms = false;
  for (const story of [page, page.header, page.footer]) {
    if (!story) continue;
    if (story.anchoredDrawings?.length) return {};
    for (const paragraph of paragraphFragmentsOfBlocks(story.fragments, true)) {
      for (const line of paragraph.lines) {
        if (line.drawings?.length) return {};
        for (const span of line.spans) {
          if (!span.fieldAtom) continue;
          fieldParagraphs.add(span.range.paragraphId);
          if (span.fieldAtom.formField) forms = true;
        }
      }
    }
  }
  return { textbox: [], fieldParagraphs, ...(!forms ? { form: [] } : {}) };
}

/** Only field text changed. All selector matches still refer to the same live nodes. */
export function retainPageTargets(previous: RetainedPage, next: RetainedPage): RetainedPage {
  const groups = matches.get(previous);
  if (groups) matches.set(next, groups);
  return next;
}

/** Query changed sheets only. A replacement of even one block gives the sheet a new entry. */
export function paintedTargets(
  root: HTMLElement,
  target: Target,
  paragraphId?: string
): readonly HTMLElement[] | NodeListOf<HTMLElement> {
  const selector = selectors[target];
  const visible = retainedPaints.get(root)?.visible;
  if (!visible || visible.length < 2) return root.querySelectorAll<HTMLElement>(selector);
  const found: HTMLElement[] = [];
  for (const page of visible) {
    let groups = matches.get(page);
    if (!groups) matches.set(page, (groups = initialMatches(page.record)));
    // A repeated PAGE result (ECMA-376 Part 1 §17.16.5.44) belongs
    // to the same header or footer paragraph on hundreds of sheets.
    if (
      target === 'field' &&
      groups.fieldParagraphs &&
      (paragraphId === undefined
        ? !groups.fieldParagraphs.size
        : !groups.fieldParagraphs.has(paragraphId))
    )
      continue;
    const elements = (groups[target] ??=
      target === 'toc'
        ? controlLayers(page.element).filter((element) => element.dataset.docxToc !== undefined)
        : Array.from(page.element.querySelectorAll<HTMLElement>(selector)));
    for (const element of elements) found.push(element);
  }
  return found;
}

/**
 * Forget what a container currently shows, so the next paint rebuilds it from records.
 *
 * Paint reuse assumes the DOM still holds what this module last put there — it keeps a page
 * whose record is identical, and an unchanged layout therefore repaints nothing at all. An
 * IME breaks that assumption: composed text lands in the painted DOM whatever the model
 * does, so a composition that ends up changing nothing (it was cancelled, or its edit was
 * refused) leaves the browser's characters on screen with no later pass that would remove
 * them. In a read-only document nothing ever heals it.
 */
export function discardRetainedPaint(container: HTMLElement): void {
  retainedPaints.delete(container);
}

/** Forget only the pages holding `nodes` (all of them when no page does): see above. */
export function discardRetainedPaintOf(container: HTMLElement, nodes: readonly Node[]): void {
  const retained = retainedPaints.get(container);
  if (!retained) return;
  const pages = retained.pages.filter((page) => !nodes.some((node) => page.element.contains(node)));
  if (pages.length === retained.pages.length) retainedPaints.delete(container);
  else {
    const byId = new Map(pages.map((page) => [page.view.id, page]));
    retainedPaints.set(container, { ...retained, pages, byId, visible: undefined });
  }
}
