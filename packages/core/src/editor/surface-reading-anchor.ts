// Keep the reader's place when another participant changes the document.
//
// A peer's edit above the viewport moves every line below it, and a peer's deletion can make the
// document shorter than the scroll offset. Without help the viewport stays at the same offset: the
// text the reader was looking at slides away, or the view shows the empty end of the last page.
// Before a remote change is laid out, the surface notes the lines in view (paragraph, source
// offset, and distance from the viewport top). After the new layout is painted, it scrolls so the
// first of those lines that still exists is at the same distance again, clamped to the scroll
// range. Geometry comes from the
// layout, never from the DOM, so a line on a page that is not materialized still resolves.
//
// A block of the host above the viewport does the same when it learns its height, which it does
// once its sheet is built. That is no change of the document, but the reader's line is held too.

import {
  caretAt,
  paragraphFragmentsOf,
  type SemanticLayout,
  type SemanticPosition,
} from '@docx-editor.dev/core/layout';
import { surfaceScroller, viewportInLayout } from './surface-pages.ts';
import { pagesOf } from '../layout/flow/view/pages-of-layout.ts';

/** One line in view, and where it was in the viewport. */
interface AnchorLine {
  readonly position: SemanticPosition;
  /** Layout points from the viewport top to the line top; negative when the line starts above. */
  readonly gap: number;
}

/** The lines the reader was looking at, first in view first, or the nearest one above the view. */
export interface ReadingAnchor {
  /** One line per paragraph in view, at most {@link MAX_ANCHOR_LINES}: the change can remove some. */
  readonly lines: readonly AnchorLine[];
  /** The scroll offset when the anchor was taken, to tell a user scroll from a clamp. */
  readonly scrollTop: number;
}

/** Enough lines to survive a deletion of the first few paragraphs in view, and a bounded walk. */
const MAX_ANCHOR_LINES = 8;

/** The top of the line that holds `position`, in layout points from the first page top. */
function lineTop(layout: SemanticLayout, position: SemanticPosition): number | null {
  const caret = caretAt(layout, position);
  const page = caret ? pagesOf(layout).page(caret.pageIndex) : undefined;
  return caret && page ? page.top + caret.y : null;
}

/** The last body line above `height`: the nearest one to a view on the blank rest of a page. */
function lineAbove(layout: SemanticLayout, height: number): AnchorLine | null {
  const pages = pagesOf(layout);
  for (let at = pages.pageAtHeight(height)?.index ?? pages.count - 1; at >= 0; at -= 1) {
    let nearest: AnchorLine | null = null;
    for (const fragment of paragraphFragmentsOf(pages.page(at)!.record)) {
      if (fragment.outOfFlow) continue;
      for (const line of fragment.lines) {
        const position = { paragraphId: fragment.paragraphId, offset: line.range.start };
        const top = lineTop(layout, position);
        if (top === null || top > height) continue;
        if (!nearest || top - height > nearest.gap) nearest = { position, gap: top - height };
      }
    }
    if (nearest) return nearest;
  }
  return null;
}

/**
 * The body lines in view, or the nearest one above when the view shows none. Null when there is
 * nothing to keep: no scroller, or a viewport at the document start (a reader there stays there).
 */
export function captureReadingAnchor(
  container: HTMLElement,
  layout: SemanticLayout,
  scale: number
): ReadingAnchor | null {
  const scroller = surfaceScroller(container);
  if (!scroller || scroller.clientHeight <= 0 || scroller.scrollTop <= 0 || !(scale > 0)) {
    return null;
  }
  const viewport = viewportInLayout(container, scroller, scale);
  const bottom = viewport.top + viewport.height;
  const lines: AnchorLine[] = [];
  const paragraphs = new Set<string>();
  const pages = pagesOf(layout);
  for (let at = pages.pageAtHeight(viewport.top)?.index ?? 0; at < pages.count; at += 1) {
    const page = pages.page(at)!;
    if (page.top + page.height <= viewport.top) continue;
    if (page.top >= bottom || lines.length >= MAX_ANCHOR_LINES) break;
    for (const fragment of paragraphFragmentsOf(page.record)) {
      if (fragment.outOfFlow || paragraphs.has(fragment.paragraphId)) continue;
      const line = fragment.lines.find((candidate) => {
        const top = page.top + candidate.box.y;
        return top + candidate.box.height > viewport.top && top < bottom;
      });
      if (!line) continue;
      const position = { paragraphId: fragment.paragraphId, offset: line.range.start };
      const resolved = lineTop(layout, position);
      if (resolved === null) continue;
      paragraphs.add(fragment.paragraphId);
      lines.push({ position, gap: resolved - viewport.top });
      if (lines.length >= MAX_ANCHOR_LINES) break;
    }
  }
  if (lines.length === 0) {
    const above = lineAbove(layout, viewport.top);
    if (above) lines.push(above);
  }
  return lines.length > 0 ? { lines, scrollTop: scroller.scrollTop } : null;
}

/**
 * The anchor for a view of the same document that can lack lines, or hold others. When `target`
 * has none of the anchored lines, the nearest line of `source` that it has comes to the top.
 */
export function readingAnchorFor(
  target: SemanticLayout,
  source: SemanticLayout,
  anchor: ReadingAnchor
): ReadingAnchor {
  if (anchor.lines.some(({ position }) => lineTop(target, position) !== null)) return anchor;
  const first = anchor.lines[0];
  const top = first && lineTop(source, first.position);
  if (!first || top === null || top === undefined) return anchor;
  const height = top - first.gap;
  const pages = pagesOf(source);
  const start = pages.pageAtHeight(height)?.index ?? pages.count - 1;
  for (let away = 0; away < pages.count; away += 1) {
    let nearest: { readonly position: SemanticPosition; readonly far: number } | null = null;
    for (const at of new Set([start - away, start + away])) {
      const page = pages.page(at);
      if (!page) continue;
      for (const fragment of paragraphFragmentsOf(page.record)) {
        const line = fragment.lines[0];
        if (fragment.outOfFlow || !line) continue;
        const far = Math.abs(page.top + line.box.y - height);
        if (nearest && far >= nearest.far) continue;
        const position = { paragraphId: fragment.paragraphId, offset: line.range.start };
        if (lineTop(target, position) !== null) nearest = { position, far };
      }
    }
    if (nearest)
      return { lines: [{ position: nearest.position, gap: 0 }], scrollTop: anchor.scrollTop };
  }
  return anchor;
}

/** Whether `layout` has the first line in view that the anchor names. */
export function holdsReadingAnchor(layout: SemanticLayout, { lines }: ReadingAnchor): boolean {
  return lines[0] !== undefined && lineTop(layout, lines[0].position) !== null;
}

/**
 * Scroll so the first anchored line that still exists is back at its distance from the viewport
 * top, clamped to the scroll range. Does nothing when the reader scrolled since the anchor was
 * taken. When every line is gone, the browser's own clamp stands. Returns whether it scrolled.
 */
export function restoreReadingAnchor(
  container: HTMLElement,
  layout: SemanticLayout,
  scale: number,
  anchor: ReadingAnchor
): boolean {
  const scroller = surfaceScroller(container);
  if (!scroller || scroller.clientHeight <= 0 || !(scale > 0)) return false;
  const max = Math.max(0, scroller.scrollHeight - scroller.clientHeight);
  // A shorter document clamps the offset to its new end; any other change is the reader's.
  const clamped = Math.abs(scroller.scrollTop - Math.min(anchor.scrollTop, max)) <= 1;
  return clamped && scrollToReadingAnchor(container, layout, scale, anchor);
}

/**
 * Put the first anchored line that `layout` still has at its distance from the viewport top, in
 * the scroller of `container`. The anchor can come from another view of the same document.
 * Returns whether it scrolled.
 */
export function scrollToReadingAnchor(
  container: HTMLElement,
  layout: SemanticLayout,
  scale: number,
  anchor: ReadingAnchor
): boolean {
  const scroller = surfaceScroller(container);
  if (!scroller || scroller.clientHeight <= 0 || !(scale > 0)) return false;
  const max = Math.max(0, scroller.scrollHeight - scroller.clientHeight);
  let target: number | null = null;
  for (const line of anchor.lines) {
    const top = lineTop(layout, line.position);
    if (top === null) continue;
    const viewport = viewportInLayout(container, scroller, scale);
    target = scroller.scrollTop + (top - line.gap - viewport.top) * scale;
    break;
  }
  if (target === null) return false;
  const next = Math.min(Math.max(0, target), max);
  if (Math.abs(next - scroller.scrollTop) < 0.5) return false;
  scroller.scrollTop = next;
  return true;
}

/** The surface's hold on the reader's line: taken at a peer's change, spent by the next paint. */
export interface ReadingAnchorKeeper {
  /** A change committed: a peer's change takes the anchor; this reader's own edit drops it. */
  note(remote: boolean): void;
  /** A host gives a block another height: takes the anchor, unless the reader edits. */
  hold(): void;
  /**
   * The surface has its new size: put the anchored line back in place. Returns whether every
   * change since the last paint was a peer's. Such a paint must not scroll to this reader's
   * caret: the reader did not move it, and may have scrolled away from it on purpose.
   */
  restore(layout: SemanticLayout, scale: number): boolean;
}

export function createReadingAnchorKeeper(
  container: HTMLElement,
  painted: () => SemanticLayout,
  scale: () => number
): ReadingAnchorKeeper {
  let anchor: ReadingAnchor | null = null;
  // The changes since the last paint: a peer's, and this reader's own.
  let peerChanged = false;
  let ownChanged = false;
  // The first change since the last paint decides: the reader still sees that layout. An
  // anchor from before the reader's own scroll is stale, so a new one replaces it.
  const take = (): void => {
    if (!anchor || surfaceScroller(container)?.scrollTop !== anchor.scrollTop)
      anchor = captureReadingAnchor(container, painted(), scale());
  };
  return {
    note(remote) {
      if (remote) peerChanged = true;
      else ownChanged = true;
      if (remote) take();
      else anchor = null;
    },
    hold() {
      if (!ownChanged) take();
    },
    restore(layout, currentScale) {
      const taken = anchor;
      const peerOnly = peerChanged && !ownChanged;
      anchor = null;
      peerChanged = false;
      ownChanged = false;
      if (taken) restoreReadingAnchor(container, layout, currentScale, taken);
      return peerOnly;
    },
  };
}
