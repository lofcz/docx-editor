import { contentControlsInLayout, type SemanticLayout } from '@docx-editor.dev/core/layout';
import { contentLeftOf, contentTopOf } from '../layout/flow/view/page-place.ts';
import { pagesOf } from '../layout/flow/view/pages-of-layout.ts';
import type { ContentControlMenuAnchor } from './content-control-widget-menu.ts';

/** Where a control's pop-up anchors: under its first drawn fragment, clamped to that page sheet. */
export function contentControlMenuAnchor(
  currentLayout: SemanticLayout,
  scale: number,
  controlId: string,
  pagesLayer: HTMLElement,
  pageOffsets?: ReadonlyMap<number, number>
): ContentControlMenuAnchor | null {
  const record = contentControlsInLayout(currentLayout).find((c) => c.id === controlId);
  const frag = record?.fragments[0];
  const page = frag ? pagesOf(currentLayout).page(frag.pageIndex) : undefined;
  if (!frag || !page) return null;
  const offsetX = pageOffsets?.get(frag.pageIndex) ?? 0;
  // The frame is drawn from the painted extent, which can reach past the line (an equation).
  const drawn = frag.paintBox ?? frag.box;
  return {
    left: (offsetX + contentLeftOf(page) + drawn.x) * scale,
    top: (contentTopOf(page) + drawn.y + drawn.height) * scale,
    element:
      [...pagesLayer.querySelectorAll<HTMLElement>('[data-docx-content-control]')]
        .find((node) => node.dataset.docxContentControl === controlId)
        ?.querySelector<HTMLElement>('.docx-content-control-boundary') ?? undefined,
    sheetLeft: offsetX * scale,
    sheetRight: (offsetX + page.record.box.width) * scale,
  };
}
