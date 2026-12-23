import { scrollBandIntoView, type ContentScrollOptions } from './surface-content-scroll.ts';
// Browser-only page viewport helpers. DOM-free document assembly lives in layout.

import {
  caretAt,
  createDocumentFurnitureSource,
  createDocumentNotesInput,
  createDocumentStyleDependencies,
  pagesToMaterialize,
  type CreateDocumentFurnitureSourceOptions,
  type CreateDocumentNotesInputOptions,
  type SemanticLayout,
  type SemanticPosition,
  type SemanticSelection,
} from '@docx-editor.dev/core/layout';
import type { HeadlessDocumentView } from '@docx-editor.dev/core/store';
import type { PageView, SheetRecord } from '../layout/flow/layout-reader.ts';
import type { LayoutPages } from '../layout/flow/view/layout-pages.ts';
import { contentTopOf } from '../layout/flow/view/page-place.ts';
import { pagesOf } from '../layout/flow/view/pages-of-layout.ts';
import type { SheetBand } from '../output/semantic-paint-sheets.ts';
import { retainedPaints } from '../output/semantic-paint-retained.ts';
import { hostWindowOf } from './host-realm.ts';

export const createSurfaceStyleDeps = createDocumentStyleDependencies;

export function createFurnitureSource(
  options: Omit<CreateDocumentFurnitureSourceOptions, 'view'> & {
    readonly session: HeadlessDocumentView;
  }
) {
  const { session, ...rest } = options;
  return createDocumentFurnitureSource({ view: session, ...rest });
}

export function createNotesLayoutInput(
  options: Omit<CreateDocumentNotesInputOptions, 'view'> & {
    readonly session: HeadlessDocumentView;
  }
) {
  const { session, ...rest } = options;
  return createDocumentNotesInput({ view: session, ...rest });
}

export function surfaceScroller(container: HTMLElement): HTMLElement | null {
  return container.closest('.docx-editor__scroll-container') as HTMLElement | null;
}

// A positioned mount can sit below a stack of w:comment cards
// (CT_Comment, ECMA-376 Part 1 §17.13.4.2) or w:ins suggestions
// (CT_RunTrackChange, §17.13.5.18). Its offsetTop is relative to that
// mount. Use the same origin as viewportInLayout, even after the stack
// changes height. Hosts without layout boxes expose only offsetTop.
export function surfaceTopInScroller(container: HTMLElement, scroller: HTMLElement): number {
  // The surface usually sits directly in the scroller or in a positioned
  // mount. These offsets are already in scroll pixels, even in a scaled host.
  const mount = container.offsetParent;
  if (mount === scroller) return container.offsetTop;
  if (mount && 'offsetParent' in mount && mount.offsetParent === scroller) {
    return (
      (mount as HTMLElement).offsetTop + mount.clientTop + container.offsetTop - mount.scrollTop
    );
  }
  const box = container.getBoundingClientRect();
  const view = scroller.getBoundingClientRect();
  if (!hasBoxes(box, view)) return container.offsetTop;
  // A static scroller may not be an offset parent. Rectangles include the
  // host transform, while scrollTop and the border use unscaled CSS pixels.
  const height = scroller.offsetHeight;
  const scale =
    height && view.height && Math.abs(view.height - height) > 0.5 ? view.height / height : 1;
  return (box.top - view.top) / scale - scroller.clientTop + scroller.scrollTop;
}

/** The scroller's horizontal scroll range, or Infinity when it reports none. */
function inlineScrollRange(scroller: HTMLElement): number {
  return Number.isFinite(scroller.scrollWidth)
    ? Math.max(0, scroller.scrollWidth - scroller.clientWidth)
    : Number.POSITIVE_INFINITY;
}

/** A right-to-left scroller: `scrollLeft` runs from 0 at its right end to negative values. */
function scrollsFromRight(scroller: HTMLElement): boolean {
  return hostWindowOf(scroller).getComputedStyle(scroller).direction === 'rtl';
}

/**
 * How far the scroller is scrolled from its left end, whatever its direction. An `offsetLeft`
 * inside `.docx-content-mount`, which is positioned and starts at the scroller's left padding
 * in both directions, then means the same thing in both. An `offsetLeft` against the scroller
 * itself does not: a right-to-left scroller reports it from its right-end origin.
 */
export function inlineScrollOffset(scroller: HTMLElement): number {
  const range = inlineScrollRange(scroller);
  return scrollsFromRight(scroller) && Number.isFinite(range)
    ? scroller.scrollLeft + range
    : scroller.scrollLeft;
}

/** Scroll to `offset` from the left end, clamped to the scroll range, whatever the direction. */
export function setInlineScrollOffset(scroller: HTMLElement, offset: number): void {
  const range = inlineScrollRange(scroller);
  const clamped = Math.min(Math.max(0, offset), range);
  scroller.scrollLeft =
    scrollsFromRight(scroller) && Number.isFinite(range) ? clamped - range : clamped;
}

/** Whether layout gave the container and scroller real boxes (a test DOM gives none). */
function hasBoxes(box: DOMRect, view: DOMRect): boolean {
  return !!(box.width || view.width || box.height || view.height || box.top || view.top);
}

/** The viewport's horizontal centre, in layout points from the container's left edge. */
export function viewportCentreX(
  container: HTMLElement,
  scroller: HTMLElement,
  scale: number
): number {
  const half = scroller.clientWidth / 2;
  const box = container.getBoundingClientRect();
  const view = scroller.getBoundingClientRect();
  if (!hasBoxes(box, view)) {
    return (inlineScrollOffset(scroller) - container.offsetLeft + half) / scale;
  }
  const left = view.left + scroller.clientLeft;
  return (left + half - box.left) / scale;
}

/**
 * Scroll sideways so the viewport's centre is `x` layout points from the container's left
 * edge, as `viewportCentreX` measured it before a rescale. Boxes, not `offsetLeft`, so the
 * padding around the content and the scroller's direction need no special case.
 */
export function centreViewportOn(
  container: HTMLElement,
  scroller: HTMLElement,
  x: number,
  scale: number
): void {
  const half = scroller.clientWidth / 2;
  const box = container.getBoundingClientRect();
  const view = scroller.getBoundingClientRect();
  if (!hasBoxes(box, view)) {
    setInlineScrollOffset(scroller, x * scale + container.offsetLeft - half);
    return;
  }
  const left = view.left + scroller.clientLeft;
  const drift = box.left + x * scale - (left + half);
  setInlineScrollOffset(scroller, inlineScrollOffset(scroller) + drift);
}

/**
 * What a rescale keeps in place, in layout points: the viewport centre, or the start edge of an
 * axis (null) where the reader stands at it and an automatic fit moves the scale.
 */
export interface ViewportCentreAnchor {
  readonly scroller: HTMLElement;
  readonly x: number | null;
  readonly y: number | null;
}

export function viewportCentreAnchor(
  container: HTMLElement,
  scale: number,
  preserveStartEdges = false
): ViewportCentreAnchor | null {
  const scroller = surfaceScroller(container);
  if (!scroller) return null;
  return {
    scroller,
    x:
      preserveStartEdges && scroller.scrollLeft === 0
        ? null
        : viewportCentreX(container, scroller, scale),
    y:
      preserveStartEdges && scroller.scrollTop === 0
        ? null
        : (scroller.scrollTop -
            surfaceTopInScroller(container, scroller) +
            scroller.clientHeight / 2) /
          scale,
  };
}

/** Put the anchored centre back in the middle of the viewport at `scale`, clamped to the range. */
export function restoreViewportCentre(
  container: HTMLElement,
  anchor: ViewportCentreAnchor,
  scale: number
): void {
  const { scroller, x, y } = anchor;
  const targetTop =
    y === null
      ? 0
      : Math.max(
          0,
          y * scale + surfaceTopInScroller(container, scroller) - scroller.clientHeight / 2
        );
  const maxTop =
    targetTop > 0 && Number.isFinite(scroller.scrollHeight)
      ? Math.max(0, scroller.scrollHeight - scroller.clientHeight)
      : null;
  if (x !== null) centreViewportOn(container, scroller, x, scale);
  else if (scroller.scrollLeft !== 0) scroller.scrollLeft = 0;
  scroller.scrollTop = maxTop === null ? targetTop : Math.min(targetTop, maxTop);
}

/**
 * Scroll the host's scroller back to the document start. A NEW document opens at its first
 * page: the scroller survives the remount, so the previous document's offset would otherwise
 * carry over, and a reader ten pages into one file opened the next file ten pages in.
 */
export function scrollToDocumentStart(container: HTMLElement): void {
  const scroller = surfaceScroller(container);
  if (!scroller) return;
  scroller.scrollTop = 0;
  scroller.scrollLeft = 0;
}

export function viewportInLayout(
  container: HTMLElement,
  scroller: HTMLElement,
  scale: number,
  height = scroller.clientHeight
): { top: number; height: number } {
  const topPx = scroller.scrollTop - surfaceTopInScroller(container, scroller);
  return { top: topPx / scale, height: height / scale };
}

/** Whether `pages` reach the end of the view of a surface that shows nothing yet. */
export function fillsFirstView(
  container: HTMLElement,
  pages: SemanticLayout['pages'],
  scale: number
): boolean {
  const height = surfaceScroller(container)?.clientHeight ?? 0;
  const last = pages.at(-1)?.box;
  return height > 0 && last !== undefined && (last.y + last.height) * scale >= height;
}

export function viewportPage(
  container: HTMLElement,
  layout: SemanticLayout,
  scale: number
): number | null {
  const scroller = surfaceScroller(container);
  const height = scroller?.clientHeight ?? 0;
  if (!scroller || height <= 0 || scale <= 0) return null;
  const viewport = viewportInLayout(container, scroller, scale, height);
  const centerY = viewport.top + viewport.height / 2;
  const pages = pagesOf(layout);
  const page = pages.pageAtHeight(centerY);
  if (!page) return null;
  // The gap below a sheet belongs to the next one here.
  return centerY < page.top + page.height ? page.index + 1 : Math.min(page.index + 2, pages.count);
}

/** How far beside the view sheets are built, so that a scroll meets text. In heights of the view. */
const REACH = 1;
const retainedNeighbors = 2;
const SINGLE_PAGE_SET: ReadonlySet<number> = new Set([0]);
const TWO_PAGE_SET: ReadonlySet<number> = new Set([0, 1]);

export function visiblePageSet(
  container: HTMLElement,
  layout: SemanticLayout,
  /** Null for the viewport alone, without the pages the selection's ends pin. */
  selection: SemanticSelection | null,
  scale: number,
  anchoredTop?: number,
  /** How far above and below the view a sheet counts, in heights of the view. */
  reach = REACH
): ReadonlySet<number> | undefined {
  const scroller = surfaceScroller(container);
  if (!scroller) return undefined;
  // A document of one or two sheets is always built whole, and its keys read no view.
  if (layout.pages.length === 1) return SINGLE_PAGE_SET;
  if (layout.pages.length === 2) return TWO_PAGE_SET;
  const height = scroller.clientHeight ?? 0;
  if (height === 0) return undefined;
  const view =
    anchoredTop === undefined
      ? viewportInLayout(container, scroller, scale, height)
      : { top: anchoredTop, height: height / scale };
  const top = Math.max(0, view.top - reach * view.height);
  const viewport = { top, height: view.top + (1 + reach) * view.height - top };
  const pinned: number[] = [];
  const collapsed =
    selection !== null &&
    selection.anchor.paragraphId === selection.head.paragraphId &&
    selection.anchor.offset === selection.head.offset;
  const positions = !selection
    ? []
    : collapsed
      ? [selection.head]
      : [selection.anchor, selection.head];
  for (const position of positions) {
    const caret = caretAt(layout, position);
    if (caret) pinned.push(caret.pageIndex);
  }
  return pagesToMaterialize({ layout, viewport, overscanPages: 0, pinnedPages: pinned });
}

/** What is painted above and below the view at once, so that a scroll meets text. In its heights. */
const MARGIN = 1 / 4;

/**
 * What each of the `pages` has in view, in the heights of its text area. The places `ends` of a
 * selection count as in view on a sheet that is on the screen: the browser holds them by their
 * elements.
 */
export function bandsInView(
  container: HTMLElement,
  layout: SemanticLayout,
  pages: ReadonlySet<number>,
  scale: number,
  ends: readonly SemanticPosition[],
  anchoredTop?: number
): ReadonlyMap<number, SheetBand> {
  const bands = new Map<number, SheetBand>();
  const scroller = surfaceScroller(container);
  if (!scroller || !(scroller.clientHeight > 0)) return bands;
  const view = viewportInLayout(container, scroller, scale);
  const top = anchoredTop ?? view.top;
  const margin = MARGIN * view.height;
  const carets = ends.map((end) => caretAt(layout, end));
  for (const index of pages) {
    const page = pagesOf(layout).page(index);
    if (!page || page.top >= top + view.height || page.top + page.height <= top) continue;
    const onPage = carets.filter((caret) => caret?.pageIndex === index);
    const start = contentTopOf(page);
    bands.set(index, {
      top: Math.min(top - margin - start, ...onPage.map((caret) => caret!.y)),
      bottom: Math.max(
        top + view.height + margin - start,
        ...onPage.map((caret) => caret!.y + caret!.height)
      ),
    });
  }
  return bands;
}

/**
 * Keep up to two nearby, already built pages for a change in scroll direction.
 * A distant jump still drops unrelated sheets. Required pages always take priority.
 */
export function retainAdjacentPages(
  layout: SemanticLayout,
  required: ReadonlySet<number> | undefined,
  previouslyBuilt: ReadonlySet<number> | undefined
): ReadonlySet<number> | undefined {
  if (!required || !previouslyBuilt) return required;
  const pages = pagesOf(layout);
  let available = 0;
  for (const index of required)
    available = Math.max(available, pages.page(index)!.record.box.width);
  const result = new Set(required);
  for (let distance = 1; distance <= retainedNeighbors; distance++) {
    for (const index of required) {
      for (const neighbor of [index - distance, index + distance]) {
        if (!previouslyBuilt.has(neighbor) || result.has(neighbor)) continue;
        const page = pages.page(neighbor);
        // A retained landscape sheet must not widen a portrait viewport.
        if (page && page.record.box.width <= available) result.add(neighbor);
        if (result.size === required.size + retainedNeighbors) return result;
      }
    }
  }
  return result.size === required.size ? required : result;
}

export function equalPageSets(
  left: ReadonlySet<number> | undefined,
  right: ReadonlySet<number> | undefined
): boolean {
  if (left === right) return true;
  if (!left || !right || left.size !== right.size) return false;
  for (const index of left) if (!right.has(index)) return false;
  return true;
}

/** Sheets start at the left edge; a narrower one stands in the middle of the widest. */
interface SheetPlacement {
  /** The width that sheets are centred in, or null when they all have the same width. */
  readonly centredIn: number | null;
  /** Room at the left for a table that reaches over the edge of its paper. */
  readonly spill: number;
}

/** Offsets by page index. Filled for the measured pages and computed for the others. */
class PageOffsets extends Map<number, number> {
  constructor(
    private readonly pages: LayoutPages,
    readonly placement: SheetPlacement,
    measured: Iterable<number>
  ) {
    super();
    const { centredIn, spill } = placement;
    if (centredIn !== null || spill !== 0)
      for (const index of measured) this.set(index, this.offsetOf(index)!);
  }

  override get(index: number): number | undefined {
    return super.get(index) ?? (this.size === 0 ? undefined : this.offsetOf(index));
  }

  private offsetOf(index: number): number | undefined {
    const page = this.pages.page(index);
    const { centredIn, spill } = this.placement;
    if (!page) return undefined;
    return (centredIn === null ? 0 : (centredIn - page.record.box.width) / 2) + spill;
  }
}

export interface SurfaceExtent {
  readonly width: number;
  readonly height: number;
  readonly pageOffsetX: ReadonlyMap<number, number>;
  readonly placement: SheetPlacement;
}

const noTableSpill = { left: 0, right: 0 };
const tableSpills = new WeakMap<SheetRecord, { left: number; right: number }>();
function tableSpill(page: SheetRecord) {
  if (!page.fragments.length) return noTableSpill;
  let spill = tableSpills.get(page);
  if (spill) return spill;
  let left = 0;
  let right = 0;
  for (const block of page.fragments) {
    if (block.kind !== 'table') continue;
    const start = page.contentBox.x - page.box.x + block.box.x;
    left = Math.max(left, -start);
    right = Math.max(right, start + block.box.width - page.box.width);
  }
  spill = { left, right };
  tableSpills.set(page, spill);
  return spill;
}

/** Whether any scroll position keeps all painted pages and exactly the same horizontal extent. */
export function canScrollWithoutMeasuringPages(
  layout: SemanticLayout,
  built: ReadonlySet<number> | undefined
): boolean {
  const pages = pagesOf(layout);
  // At either document edge, even a one-pixel viewport keeps the visible sheet
  // and up to retainedNeighbors sheets that are already painted.
  if (pages.count === 0 || pages.count > 1 + retainedNeighbors || built?.size !== pages.count)
    return false;
  const { width } = pages.page(0)!.record.box;
  return [...built].every((index) => {
    const { record } = pages.page(index)!;
    const spill = tableSpill(record);
    return record.box.width === width && !spill.left && !spill.right;
  });
}

export function surfaceExtent(
  layout: SemanticLayout,
  materialize: ReadonlySet<number> | undefined
): SurfaceExtent {
  const pages = pagesOf(layout);
  const measured = materialize ?? Array.from({ length: pages.count }, (_, index) => index);
  let width = 0;
  let narrowest = Infinity;
  const wideTables: { page: PageView; spill: ReturnType<typeof tableSpill> }[] = [];
  for (const index of measured) {
    const page = pages.page(index);
    if (!page) continue;
    width = Math.max(width, page.record.box.width);
    narrowest = Math.min(narrowest, page.record.box.width);
    const spill = tableSpill(page.record);
    if (spill.left || spill.right) wideTables.push({ page, spill });
  }
  const centredIn = narrowest < width ? width : null;
  // Keep the paper and its columns at their authored size. Include an exceptional
  // table's outer cells in the editor's horizontal scroll range.
  let left = 0;
  let right = width;
  for (const { page, spill } of wideTables) {
    const own = page.record.box.width;
    const x = centredIn === null ? 0 : (centredIn - own) / 2;
    left = Math.min(left, x - spill.left);
    right = Math.max(right, x + own + spill.right);
  }
  const placement = { centredIn, spill: left < 0 ? -left : 0 };
  return {
    width: right - left,
    height: pages.height.value,
    placement,
    pageOffsetX: new PageOffsets(pages, placement, measured),
  };
}

export function equalSurfaceExtents(left: SurfaceExtent, right: SurfaceExtent): boolean {
  return (
    left.width === right.width &&
    left.height === right.height &&
    left.placement.centredIn === right.placement.centredIn &&
    left.placement.spill === right.placement.spill
  );
}

/** The left offset that a sheet element has now. A new sheet stands at the left edge. */
const appliedLeft = new WeakMap<HTMLElement, number>();
/** Built pages whose sheet widens its clip for a table past the paper, per pages layer. */
const spilledPages = new WeakMap<HTMLElement, ReadonlySet<HTMLElement>>();

/** Let a table wider than the paper paint past the sheet, and undo it once the table fits. */
function applyTableSpill(pagesLayer: HTMLElement, scale: number): void {
  const before = spilledPages.get(pagesLayer);
  let now: Set<HTMLElement> | undefined;
  for (const { record, element } of retainedPaints.get(pagesLayer)?.visible ?? []) {
    const { left, right } = tableSpill(record);
    if (!left && !right) continue;
    const clipLeft = `${-left * scale}px`;
    const clipRight = `${-right * scale}px`;
    if (element.style.getPropertyValue('--docx-table-clip-left') !== clipLeft)
      element.style.setProperty('--docx-table-clip-left', clipLeft);
    if (element.style.getPropertyValue('--docx-table-clip-right') !== clipRight)
      element.style.setProperty('--docx-table-clip-right', clipRight);
    if (!element.hasAttribute('data-table-overflow')) element.dataset.tableOverflow = '';
    (now ??= new Set()).add(element);
  }
  for (const element of before ?? []) {
    if (now?.has(element)) continue;
    delete element.dataset.tableOverflow;
    element.style.removeProperty('--docx-table-clip-left');
    element.style.removeProperty('--docx-table-clip-right');
  }
  if (now) spilledPages.set(pagesLayer, now);
  else spilledPages.delete(pagesLayer);
}

/** Place each drawn sheet horizontally inside the extent. */
export function applyPageOffsets(
  pagesLayer: HTMLElement,
  extent: SurfaceExtent,
  scale: number
): void {
  applyTableSpill(pagesLayer, scale);
  for (const { view, element } of retainedPaints.get(pagesLayer)?.pages ?? []) {
    const left = (extent.pageOffsetX.get(view.index) ?? 0) * scale;
    if ((appliedLeft.get(element) ?? 0) === left) continue;
    element.style.left = `${left}px`;
    appliedLeft.set(element, left);
  }
}

/** A repaint at a new scale preserves the centre of the scroller and the IME anchor. */
export function createScaleChange(host: {
  container(): HTMLElement;
  scale(): number;
  apply(scale: number): void;
  owedAnchor(): ReturnType<typeof viewportCentreAnchor>;
  hold(anchor: ReturnType<typeof viewportCentreAnchor>): boolean;
  flushLayout(): void;
  render(notify?: boolean): void;
  rematerialize(): void;
}) {
  const { flushLayout, render, rematerialize } = host;
  return (nextScale: number, preserveStartEdges = false) => {
    if (!(nextScale > 0) || !Number.isFinite(nextScale)) return false;
    const scale = host.scale();
    if (nextScale === scale) return true;

    // A REPAINT, NOT A RELAYOUT. Layout is in points and every measurer measures at one
    // scale whatever the zoom (`MEASUREMENT_SCALE`, or a host measurer that answers in
    // points), so the layout in hand is the layout at the new scale too. Only the painted
    // pages, which multiply by `scale`, change. Re-running layout here made every zoom step
    // a full pass over the document. TOTAL by construction: a zoom click gets an answer,
    // never an exception. The anchor read and the paint are inside the guard, and the
    // rollback carries its own.
    try {
      // Land an owed layout pass first, so the paint below shows the current revision and
      // the anchor reads current geometry. Buffered typing stays buffered: it lands on its
      // own timer and repaints, at the new scale, as it did before.
      flushLayout();
      // Preserve the viewport centre in layout coordinates across the repaint.
      const anchor =
        host.owedAnchor() ?? viewportCentreAnchor(host.container(), scale, preserveStartEdges);
      host.apply(nextScale);
      // An input method is composing into the painted page: every page rebuilds at a new
      // scale, which would replace its nodes. The paint waits for `compositionend`, as a
      // collaborator's layout does (see `render`), and restores the centre then.
      if (host.hold(anchor)) return true;
      render();
      if (anchor) {
        restoreViewportCentre(host.container(), anchor, nextScale);
        // The paint above chose its pages for the scroll offset the viewport had BEFORE the
        // restore. Building the destination band here keeps the zoom to one turn; leaving it
        // to the scroll listener showed the user shells for a frame.
        rematerialize();
      }
      return true;
    } catch {
      host.apply(scale);
      // NESTED, because the rollback paints too: whatever failed the rescale can fail the
      // recovery, and the caller still has to be told "no". The previous paint stands, and
      // the next commit or scroll repaints it.
      try {
        render(false);
      } catch {
        /* nothing left to try; the answer below is the whole contract */
      }
      return false;
    }
  };
}
/**
 * Scroll the surface's container so a band of CONTENT space is in view.
 *
 * Layout coordinates, scaled here — never element measurement. The page a reveal is
 * asked for is usually one that has not been materialized yet, so it has no element to
 * read a position from; the records always know where it is.
 */
export function scrollSurfaceToContentY(
  container: HTMLElement,
  scale: number,
  payOwedPaint: () => void,
  rematerialize: () => void,
  contentY: number,
  contentHeight: number,
  options?: ContentScrollOptions
): boolean {
  const scroller = surfaceScroller(container);
  if (!scroller || scroller.clientHeight === 0) return false;
  payOwedPaint();
  const top = contentY * scale + surfaceTopInScroller(container, scroller);
  if (!scrollBandIntoView(scroller, top, contentHeight * scale, options)) return true;
  // Materialization follows the scroller, and a programmatic scroll fires `scroll`
  // asynchronously — repaint now so the revealed page is BUILT rather than a blank
  // sheet the caller has to scroll again to fill.
  rematerialize();
  return true;
}
