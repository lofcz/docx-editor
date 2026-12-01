// Browser-only page viewport helpers. DOM-free document assembly lives in layout.

import {
  caretAt,
  createDocumentFurnitureSource,
  createDocumentNotesInput,
  createDocumentStyleDependencies,
  pagesToMaterialize,
  type CreateDocumentFurnitureSourceOptions,
  type CreateDocumentNotesInputOptions,
  type PageRecord,
  type SemanticLayout,
  type SemanticSelection,
} from '@docx-editor.dev/core/layout';
import type { HeadlessDocumentView } from '@docx-editor.dev/core/store';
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
function hasBoxes(container: HTMLElement, scroller: HTMLElement): boolean {
  const containerRect = container.getBoundingClientRect();
  const scrollerRect = scroller.getBoundingClientRect();
  return containerRect.width !== 0 || scrollerRect.width !== 0;
}

/** The viewport's horizontal centre, in layout points from the container's left edge. */
export function viewportCentreX(
  container: HTMLElement,
  scroller: HTMLElement,
  scale: number
): number {
  const half = scroller.clientWidth / 2;
  if (!hasBoxes(container, scroller)) {
    return (inlineScrollOffset(scroller) - container.offsetLeft + half) / scale;
  }
  const left = scroller.getBoundingClientRect().left + scroller.clientLeft;
  return (left + half - container.getBoundingClientRect().left) / scale;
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
  if (!hasBoxes(container, scroller)) {
    setInlineScrollOffset(scroller, x * scale + container.offsetLeft - half);
    return;
  }
  const left = scroller.getBoundingClientRect().left + scroller.clientLeft;
  const drift = container.getBoundingClientRect().left + x * scale - (left + half);
  setInlineScrollOffset(scroller, inlineScrollOffset(scroller) + drift);
}

/** Capture the reader's position before rescaling, then restore it after the new pages are painted. */
export function viewportAnchorForZoom(
  container: HTMLElement,
  scale: number,
  preserveStartEdges: boolean
): ((nextScale: number) => void) | null {
  const scroller = surfaceScroller(container);
  if (!scroller) return null;
  const x =
    preserveStartEdges && scroller.scrollLeft === 0
      ? null
      : viewportCentreX(container, scroller, scale);
  const y =
    preserveStartEdges && scroller.scrollTop === 0
      ? null
      : (scroller.scrollTop - container.offsetTop + scroller.clientHeight / 2) / scale;
  return (nextScale) => {
    const top =
      y === null ? 0 : Math.max(0, y * nextScale + container.offsetTop - scroller.clientHeight / 2);
    const max =
      top > 0 && Number.isFinite(scroller.scrollHeight)
        ? Math.max(0, scroller.scrollHeight - scroller.clientHeight)
        : null;
    if (x !== null) centreViewportOn(container, scroller, x, nextScale);
    else if (scroller.scrollLeft !== 0) scroller.scrollLeft = 0;
    scroller.scrollTop = max === null ? top : Math.min(top, max);
  };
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
  height: number
): { top: number; height: number } {
  const containerRect = container.getBoundingClientRect();
  const scrollerRect = scroller.getBoundingClientRect();
  const topPx =
    scroller.scrollTop !== 0 && containerRect.top === 0 && scrollerRect.top === 0
      ? scroller.scrollTop - container.offsetTop
      : scrollerRect.top + scroller.clientTop - containerRect.top;
  return { top: topPx / scale, height: height / scale };
}

export function viewportPage(
  container: HTMLElement,
  layout: SemanticLayout,
  scale: number
): number | null {
  const scroller = surfaceScroller(container);
  const height = scroller?.clientHeight ?? 0;
  if (!scroller || height <= 0 || layout.pages.length === 0 || scale <= 0) {
    return null;
  }
  const viewport = viewportInLayout(container, scroller, scale, height);
  const centerY = viewport.top + viewport.height / 2;
  for (const page of layout.pages) {
    if (centerY < page.box.y + page.box.height) return page.index + 1;
  }
  return layout.pages.length;
}

const overscanPages = 1;
const retainedNeighbors = 2;
const SINGLE_PAGE_SET: ReadonlySet<number> = new Set([0]);
const TWO_PAGE_SET: ReadonlySet<number> = new Set([0, 1]);

export function visiblePageSet(
  container: HTMLElement,
  layout: SemanticLayout,
  selection: SemanticSelection,
  scale: number,
  anchoredTop?: number
): ReadonlySet<number> | undefined {
  const scroller = surfaceScroller(container);
  if (!scroller) return undefined;
  // With overscanPages = 1, every sheet of a 1- or 2-page document is always built when visible.
  // Avoid per-keystroke getBoundingClientRect / clientHeight layout reads on short documents.
  if (layout.pages.length === 1) return SINGLE_PAGE_SET;
  if (layout.pages.length === 2) return TWO_PAGE_SET;
  const height = scroller.clientHeight ?? 0;
  if (height === 0) return undefined;
  const viewport =
    anchoredTop === undefined
      ? viewportInLayout(container, scroller, scale, height)
      : { top: anchoredTop, height: height / scale };
  const pinned: number[] = [];
  const collapsed =
    selection.anchor.paragraphId === selection.head.paragraphId &&
    selection.anchor.offset === selection.head.offset;
  const positions = collapsed ? [selection.head] : [selection.anchor, selection.head];
  for (const position of positions) {
    const caret = caretAt(layout, position);
    if (caret) pinned.push(caret.pageIndex);
  }
  return pagesToMaterialize({ layout, viewport, overscanPages, pinnedPages: pinned });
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
  let available = 0;
  for (const index of required) {
    const page = layout.pages[index]!;
    available = Math.max(available, page.box.x + page.box.width);
  }
  const result = new Set(required);
  for (let distance = 1; distance <= retainedNeighbors; distance++) {
    for (const index of required) {
      for (const neighbor of [index - distance, index + distance]) {
        if (!previouslyBuilt.has(neighbor) || result.has(neighbor)) continue;
        const page = layout.pages[neighbor];
        // A retained landscape sheet must not widen a portrait viewport.
        if (page && page.box.x + page.box.width <= available) result.add(neighbor);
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

export interface SurfaceExtent {
  readonly width: number;
  readonly height: number;
  readonly pageOffsetX: ReadonlyMap<number, number>;
}

type SurfacePage = SemanticLayout['pages'][number];
const noTableSpill = { left: 0, right: 0 };
const tableSpills = new WeakMap<SurfacePage, { left: number; right: number }>();
function tableSpill(page: SurfacePage) {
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
  const { pages } = layout;
  const first = pages[0];
  // At either document edge, even a one-pixel viewport keeps the visible sheet,
  // its overscan, and up to retainedNeighbors sheets that are already painted.
  if (
    !first ||
    pages.length > 1 + overscanPages + retainedNeighbors ||
    built?.size !== pages.length
  )
    return false;
  return pages.every((page) => {
    const spill = tableSpill(page);
    return (
      page.box.x === first.box.x &&
      page.box.width === first.box.width &&
      !spill.left &&
      !spill.right
    );
  });
}

export function surfaceExtent(
  layout: SemanticLayout,
  materialize: ReadonlySet<number> | undefined
): SurfaceExtent {
  const last = layout.pages[layout.pages.length - 1];
  const height = last ? last.box.y + last.box.height : 0;
  const widthPages = materialize
    ? layout.pages.filter((page) => materialize.has(page.index))
    : layout.pages;
  let width = 0;
  const wideTables = [];
  for (const page of widthPages) {
    width = Math.max(width, page.box.x + page.box.width);
    const spill = tableSpill(page);
    if (spill.left || spill.right) wideTables.push({ page, spill });
  }
  const pageOffsetX = new Map<number, number>();
  if (new Set(widthPages.map((page) => page.box.width)).size > 1) {
    for (const page of layout.pages) {
      pageOffsetX.set(page.index, (width - page.box.width) / 2 - page.box.x);
    }
  }
  // Keep the paper and its columns at their authored size. Include an exceptional
  // table's outer cells in the editor's horizontal scroll range.
  let left = 0;
  let right = width;
  for (const { page, spill } of wideTables) {
    const x = page.box.x + (pageOffsetX.get(page.index) ?? 0);
    left = Math.min(left, x - spill.left);
    right = Math.max(right, x + page.box.width + spill.right);
  }
  if (left < 0) {
    for (const page of layout.pages) {
      pageOffsetX.set(page.index, (pageOffsetX.get(page.index) ?? 0) - left);
    }
  }
  return { width: right - left, height, pageOffsetX };
}

export function equalSurfaceExtents(left: SurfaceExtent, right: SurfaceExtent): boolean {
  if (
    left.width !== right.width ||
    left.height !== right.height ||
    left.pageOffsetX.size !== right.pageOffsetX.size
  ) {
    return false;
  }
  for (const [index, offset] of left.pageOffsetX) {
    if (right.pageOffsetX.get(index) !== offset) return false;
  }
  return true;
}

interface AppliedPageOffsetsState {
  readonly scale: number;
  readonly pageCount: number;
  readonly extent: SurfaceExtent;
}
const appliedPageOffsetsState = new WeakMap<HTMLElement, AppliedPageOffsetsState>();

function applyPageOffsetToElement(
  element: HTMLElement,
  page: PageRecord,
  extent: SurfaceExtent,
  scale: number
): void {
  const offsetX = extent.pageOffsetX.get(page.index) ?? 0;
  const nextLeft = `${(page.box.x + offsetX) * scale}px`;
  if (element.style.left !== nextLeft) element.style.left = nextLeft;
  if (element.dataset.materialized !== 'true') return;
  const { left, right } = tableSpill(page);
  if (left || right) {
    const clipLeft = `${-left * scale}px`;
    const clipRight = `${-right * scale}px`;
    if (element.style.getPropertyValue('--docx-table-clip-left') !== clipLeft)
      element.style.setProperty('--docx-table-clip-left', clipLeft);
    if (element.style.getPropertyValue('--docx-table-clip-right') !== clipRight)
      element.style.setProperty('--docx-table-clip-right', clipRight);
    if (!element.hasAttribute('data-table-overflow')) element.dataset.tableOverflow = '';
  } else if (element.hasAttribute('data-table-overflow')) {
    delete element.dataset.tableOverflow;
    element.style.removeProperty('--docx-table-clip-left');
    element.style.removeProperty('--docx-table-clip-right');
  }
}

/**
 * Place each built page horizontally inside the extent.
 *
 * The painter reconciles page children in record order, including virtual shells, so indexing
 * that retained list is O(1); a selector here used to make one DOM query for every page on
 * every keystroke (hundreds of queries in a long document). When scale, page count, and
 * surface extent are unchanged, non-materialized virtual shells keep their existing left
 * offset and only materialized sheets (plus any fresh shell without a left offset) update.
 */
export function applyPageOffsets(
  pagesLayer: HTMLElement,
  layout: SemanticLayout,
  extent: SurfaceExtent,
  scale: number
): void {
  const previous = appliedPageOffsetsState.get(pagesLayer);
  const children = pagesLayer.children;
  if (
    previous &&
    previous.scale === scale &&
    previous.pageCount === layout.pages.length &&
    children.length === layout.pages.length &&
    equalSurfaceExtents(previous.extent, extent)
  ) {
    for (let i = 0; i < children.length; i += 1) {
      const element = children[i] as HTMLElement;
      // Virtual unmaterialized shells are empty divs; `firstChild === null` avoids touching
      // the `DOMStringMap` proxy across hundreds of shells on every keystroke.
      if (element.firstChild === null || element.dataset.materialized !== 'true') continue;
      const page = layout.pages[i];
      if (page && element.dataset.pageIndex === String(page.index)) {
        applyPageOffsetToElement(element, page, extent, scale);
      }
    }
    return;
  }
  for (const page of layout.pages) {
    const element = children.item(page.index) as HTMLElement | null;
    if (element?.dataset.pageIndex !== String(page.index)) continue;
    applyPageOffsetToElement(element, page, extent, scale);
  }
  appliedPageOffsetsState.set(pagesLayer, {
    scale,
    pageCount: layout.pages.length,
    extent,
  });
}
