// Which pages are worth building in detail (task 9.4).
//
// A five-hundred-page document has five hundred pages of records, and a screen holds two.
// Painting all of them costs memory and time for content nobody is looking at, and it is the
// difference between a document that opens and one that hangs.
//
// What must still be materialized beyond the visible window:
//
//   OVERSCAN   a band above and below, so scrolling reveals painted pages rather than blank
//              ones that fill in a frame later
//   CARET      the page the caret is on, even scrolled far away — a keystroke has to land
//              somewhere, and the answer must not depend on where the document is scrolled
//   SELECTION  every page a selection touches, for the same reason: copying a selection
//              that runs off-screen must not copy only the part that happens to be visible
//
// Geometry only. Nothing here reads the DOM; a viewport is two numbers the host supplies.

import type { LayoutPages } from './flow/view/layout-pages.ts';
import { pagesOf } from './flow/view/pages-of-layout.ts';
import type { SemanticLayout } from './semantic-records.ts';

/** The visible band of the document, in layout units. */
export interface ViewportWindow {
  /** Distance from the top of the document to the top of the visible area, in layout units. */
  readonly top: number;
  readonly height: number;
}

/**
 * Which pages to build in detail.
 *
 * A page left out keeps its size and position but no content, so the document's height and page
 * count are unchanged and scrolling to it reveals it rather than reflowing everything below.
 */
export interface MaterializationInput {
  readonly layout: SemanticLayout;
  /** Omitted means "no viewport": everything is materialized, which is the honest default. */
  readonly viewport?: ViewportWindow;
  /** Extra pages kept ready either side of the visible band. */
  readonly overscanPages?: number;
  /** Pages that must be built wherever they are — caret, selection, a search hit. */
  readonly pinnedPages?: Iterable<number>;
}

/**
 * The page indices to build in detail.
 *
 * Returns indices rather than records so a caller can compare cheaply against what it
 * already has mounted, and so the decision can be made without touching the layout.
 */
export function pagesToMaterialize(input: MaterializationInput): Set<number> {
  const { viewport } = input;
  const pages = pagesOf(input.layout);
  const selected = new Set<number>();

  // No viewport means the caller has not said what it can see. Materializing everything is
  // the safe reading: a wrong guess here silently drops content from print or export.
  if (!viewport) {
    for (let index = 0; index < pages.count; index += 1) selected.add(index);
    return selected;
  }

  const band = pagesInBand(pages, viewport);
  if (band) {
    const overscan = Math.max(0, Math.trunc(input.overscanPages ?? 1));
    const to = Math.min(pages.count - 1, band.last + overscan);
    for (let index = Math.max(0, band.first - overscan); index <= to; index += 1)
      selected.add(index);
  }

  for (const pinned of input.pinnedPages ?? []) {
    if (pinned >= 0 && pinned < pages.count) selected.add(pinned);
  }
  return selected;
}

/**
 * The pages on screen. A page whose last pixel touches the edge of the band counts. In a gap or
 * past the end it is the page nearest to the top of the band: something is always built.
 */
function pagesInBand(
  pages: LayoutPages,
  { top, height }: ViewportWindow
): { readonly first: number; readonly last: number } | null {
  const above = pages.pageAtHeight(top);
  const last = pages.pageAtHeight(top + height);
  if (!above || !last) return null;
  if (above.top + above.height >= top) return { first: above.index, last: last.index };
  const below = pages.page(above.index + 1);
  if (!below) return { first: above.index, last: above.index };
  if (below.index <= last.index) return { first: below.index, last: last.index };
  const nearest = top - (above.top + above.height) <= below.top - top ? above : below;
  return { first: nearest.index, last: nearest.index };
}
