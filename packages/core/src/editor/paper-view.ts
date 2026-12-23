// The print view: the paper pages of an open document, to look at.
//
// It paints with the painter of the editing surface and builds only the pages near the viewport,
// as the surface does. It has no caret, no input and no block controls: the document changes
// through the surface's own commands (page setup, undo), and the view then shows the new pages.

import type { SemanticLayout } from '@docx-editor.dev/core/layout';
import { pagesOf } from '../layout/flow/view/pages-of-layout.ts';
import { detachDrawingUrlRegistry } from '../output/semantic-paint-drawings.ts';
import { paintSemanticLayoutWithAuthorSlots } from '../output/semantic-paint.ts';
import type { PaperLayout, PaperPages, PaperReader } from './paper-pages.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import {
  captureReadingAnchor,
  holdsReadingAnchor,
  readingAnchorFor,
  scrollToReadingAnchor,
  type ReadingAnchor,
} from './surface-reading-anchor.ts';
import {
  applyPageOffsets,
  equalPageSets,
  retainAdjacentPages,
  surfaceExtent,
  viewportPage,
  visiblePageSet,
} from './surface-pages.ts';

/** Where the reader is. @public */
export interface PaperPlace {
  /** The page in the middle of the view, from 1. */
  readonly page: number;
  /** The number of pages, or null while the last ones are still laid out. */
  readonly pages: number | null;
}

/** @public */
export interface PaperViewOptions {
  /** CSS pixels for one point, as `EditorSnapshot` reports it: 96/72 at 100 % zoom. */
  readonly scale: number;
  /** Told which page is in the middle of the view, after new pages and while the reader scrolls. */
  readonly onPages?: (place: PaperPlace) => void;
  /** Told when the document cannot be laid out. */
  readonly onError?: (error: unknown) => void;
}

/** @public */
export interface PaperView {
  /** The first pages are on screen, at the place the reader left in the editor. */
  readonly ready: Promise<void>;
  setScale(scale: number): void;
  /** Show the editor again at the place the reader left here. Call it once the editor is visible. */
  returnToEditor(): void;
  destroy(): void;
}

/**
 * Show `pages` in `host`, an empty element inside a `.docx-editor__scroll-container`. Open it
 * while the editor is still laid out, so the view can start where the reader was.
 * @public
 */
export function mountPaperView(
  surface: PaginatedSurface,
  pages: PaperPages,
  host: HTMLElement,
  options: PaperViewOptions
): PaperView {
  const document = host.ownerDocument;
  const container = document.createElement('div');
  container.className = 'docx-paginated-surface docx-paper-view';
  container.setAttribute('data-docx-paper-view', '');
  host.append(container);
  let layer = createLayer();
  let scale = options.scale;
  let shown: PaperLayout | null = null;
  /** Pages after the shown ones are still laid out. */
  let open = false;
  let built: ReadonlySet<number> | undefined;
  let destroyed = false;
  let frame = 0;
  let anchor: ReadingAnchor | null = captureReadingAnchor(
    surface.hostElement(),
    surface.layout(),
    surface.overlayCoordinates().paintScale
  );
  /** The place in the editor, and the offset that shows it here until the reader scrolls. */
  const left = anchor;
  let leftLayout: SemanticLayout | null = surface.layout();
  let opened: number | null = null;
  const offset = () => container.closest('.docx-editor__scroll-container')?.scrollTop ?? 0;
  /** Moves the pages under a reader who stands still, who is still where they came from. */
  function whileStill(move: () => void): void {
    const still = !shown || opened === offset();
    move();
    opened = still ? offset() : null;
  }

  function createLayer(): HTMLElement {
    const element = document.createElement('div');
    element.className = 'docx-pages';
    element.setAttribute('role', 'document');
    container.append(element);
    return element;
  }

  function size(layout: SemanticLayout, visible: ReadonlySet<number> | undefined): void {
    const extent = surfaceExtent(layout, visible);
    applyPageOffsets(layer, extent, scale);
    for (const element of [layer, container]) {
      element.style.width = `${extent.width * scale}px`;
      element.style.height = `${extent.height * scale}px`;
    }
  }

  function paint(onlyWhenPagesChange = false): void {
    if (!shown || destroyed) return;
    const { layout, paint: how, authorSlots } = shown;
    const visible = visiblePageSet(container, layout, null, scale);
    const next = retainAdjacentPages(layout, visible, onlyWhenPagesChange ? built : undefined);
    if (onlyWhenPagesChange && equalPageSets(next, built)) return;
    built = next;
    paintSemanticLayoutWithAuthorSlots(
      layer,
      layout,
      {
        ...how,
        scale,
        ariaHidden: false,
        fieldShading: 'never',
        shadeFormFields: false,
        showParagraphMarks: false,
        paper: true,
        ...(next ? { materialize: next } : {}),
      },
      authorSlots,
      'text'
    );
    size(layout, visible);
  }

  function show(next: PaperLayout, more = false): void {
    whileStill(() => replace(next, more));
    place = null;
    tellPlace();
  }

  function replace(next: PaperLayout, more: boolean): void {
    let keep = shown ? captureReadingAnchor(container, shown.layout, scale) : anchor;
    const from = shown?.layout ?? leftLayout;
    if (keep && from) keep = readingAnchorFor(next.layout, from, keep);
    anchor = null;
    leftLayout = null;
    if (shown && shown.paint.imageUrlPort !== next.paint.imageUrlPort) {
      // The pictures of another layout session have their own object URLs.
      detachDrawingUrlRegistry(layer);
      layer.remove();
      layer = createLayer();
    }
    shown = next;
    open = more;
    // The page range exists before the scroll, so the target can be reached, and one paint follows.
    size(next.layout, undefined);
    if (keep) scrollToReadingAnchor(container, next.layout, scale, keep);
    paint();
  }

  let place: PaperPlace | null = null;
  function tellPlace(): void {
    if (!shown) return;
    const pages = open ? null : pagesOf(shown.layout).count;
    const page = viewportPage(container, shown.layout, scale) ?? 1;
    if (place?.page === page && place.pages === pages) return;
    options.onPages?.((place = { page, pages }));
  }

  let wanted = 0;
  /** The place that the reader comes from can stand long before the last page does. */
  const readerOf = (request: number, seen: () => void): PaperReader => ({
    holds: (layout) => !anchor || holdsReadingAnchor(layout, anchor),
    show(paper) {
      if (destroyed || request !== wanted) return;
      show(paper, true);
      seen();
    },
  });
  async function refresh(seen?: () => void): Promise<void> {
    const request = (wanted += 1);
    try {
      const next = await pages.settled(true, shown || !seen ? undefined : readerOf(request, seen));
      if (!destroyed && request === wanted && next !== shown) show(next);
    } catch (error) {
      if (!destroyed && request === wanted) options.onError?.(error);
    }
  }

  const onScroll = () => {
    if (frame) return;
    frame = document.defaultView!.requestAnimationFrame(() => {
      frame = 0;
      paint(true);
      tellPlace();
    });
  };
  const scroller = container.closest('.docx-editor__scroll-container');
  scroller?.addEventListener('scroll', onScroll, { passive: true });
  const Resize = document.defaultView?.ResizeObserver;
  const resized = Resize && scroller ? new Resize(onScroll) : null;
  if (scroller) resized?.observe(scroller);
  const unsubscribe = pages.subscribe(() => void refresh());
  const ready = new Promise<void>((resolve) => void refresh(resolve).then(resolve));

  return {
    ready,
    setScale(next) {
      if (next === scale || !(next > 0)) return;
      const layout = shown?.layout;
      if (!layout) return void (scale = next);
      whileStill(() => {
        const keep = captureReadingAnchor(container, layout, scale);
        scale = next;
        size(layout, undefined);
        if (keep) scrollToReadingAnchor(container, layout, scale, keep);
        paint();
      });
    },
    returnToEditor() {
      // Paper can lack the lines that the reader left, so its first line is another place.
      const still = !shown || opened === offset();
      const place = still ? left : captureReadingAnchor(container, shown!.layout, scale);
      const editor = surface.hostElement();
      const editorScroller = editor.closest('.docx-editor__scroll-container');
      if (place)
        scrollToReadingAnchor(
          editor,
          surface.layout(),
          surface.overlayCoordinates().paintScale,
          still ? place : readingAnchorFor(surface.layout(), shown!.layout, place)
        );
      else if (shown && editorScroller) editorScroller.scrollTop = 0;
    },
    destroy() {
      if (destroyed) return;
      destroyed = true;
      unsubscribe();
      resized?.disconnect();
      scroller?.removeEventListener('scroll', onScroll);
      if (frame) document.defaultView!.cancelAnimationFrame(frame);
      detachDrawingUrlRegistry(layer);
      container.remove();
    },
  };
}
