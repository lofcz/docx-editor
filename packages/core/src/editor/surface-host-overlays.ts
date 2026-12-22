// Overlay sheets that a host adds over the painted pages.
//
// The host paints presentation that belongs to the reader, not to the document: what an
// assistant just changed, a guided tour, a lesson timer beside a block. The surface calls the
// painter with each rendered frame, so the marks follow edits, zoom and page virtualization,
// and only the materialized pages need geometry. The sheet is furniture: it takes no pointer
// events, it is hidden from assistive technology, and print and export never see it.

import {
  overlaySheet,
  sizeOverlaySheets,
  type SurfaceOverlayFrame,
  type SurfaceOverlayPainter,
} from './surface-overlay-sheet.ts';

/** One registered overlay. @public */
export interface SurfaceHostOverlay {
  /** Paint again against the current frame, after the host changed what it shows. */
  repaint(): void;
  /** Remove the sheet and stop painting. */
  remove(): void;
}

/** The overlays that hosts added to one surface, stacked in the order they were added. */
export function createHostOverlays(deps: {
  readonly document: Document;
  /** The first engine sheet above host overlays: the selection and highlights stay on top. */
  readonly above: HTMLElement;
  frame(layer: HTMLElement): SurfaceOverlayFrame;
}) {
  const overlays = new Map<HTMLElement, SurfaceOverlayPainter>();
  const paintOne = (layer: HTMLElement, painter: SurfaceOverlayPainter): void => {
    try {
      painter(deps.frame(layer));
    } catch (error) {
      // Reader furniture must never stop the page it decorates.
      console.error('A host overlay failed to paint.', error);
    }
  };
  return {
    add(className: string, painter: SurfaceOverlayPainter): SurfaceHostOverlay {
      const layer = overlaySheet(deps.document, className);
      deps.above.parentElement?.insertBefore(layer, deps.above);
      sizeOverlaySheets([layer], deps.above.style.width, deps.above.style.height);
      overlays.set(layer, painter);
      paintOne(layer, painter);
      return {
        repaint: () => {
          if (overlays.has(layer)) paintOne(layer, painter);
        },
        remove: () => {
          overlays.delete(layer);
          layer.remove();
        },
      };
    },
    paint(width: string, height: string): void {
      if (overlays.size === 0) return;
      sizeOverlaySheets([...overlays.keys()], width, height);
      for (const [layer, painter] of overlays) paintOne(layer, painter);
    },
    destroy(): void {
      for (const layer of overlays.keys()) layer.remove();
      overlays.clear();
    },
  };
}
