// What a save writes besides the session's package: each VML text box that fits its text
// (`v:textbox`, ECMA-376 Part 4, 19.1.2.22) set to the height the pages show it at.
// `store/package/vml-fit-height-export.ts` holds the package rule; this reads the layout.

import { forEachSemanticDrawing } from '../layout/semantic-record-queries.ts';
import type { PreparedSave } from '../store/package/prepared-save.ts';
import type { LaidOutVmlTextboxHeight } from '../store/package/vml-fit-height-export.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { partOfNodeId } from './surface-scope.ts';

/**
 * Whether each surface's layout uses its final text measurement. A save while fonts still load
 * would write a height measured with fallback metrics, so the authored height stays until then.
 * A surface with no entry, such as one mounted with a host measurer, is final.
 */
const finalLayout = new WeakMap<PaginatedSurface, () => boolean>();

/** Report whether `surface`'s layout is measured with its final fonts (see {@link finalLayout}). */
export function registerFinalLayout(surface: PaginatedSurface, isFinal: () => boolean): void {
  finalLayout.set(surface, isFinal);
}

/** Each laid-out text box that took its text's height, with the part that holds it. */
function laidOutTextboxHeights(surface: PaginatedSurface): LaidOutVmlTextboxHeight[] {
  const heights: LaidOutVmlTextboxHeight[] = [];
  const seen = new Set<string>();
  forEachSemanticDrawing(surface.layout(), ({ drawing }) => {
    // `extentHeight` is set only when the box fitted its height to its text.
    const heightPt = drawing.textboxStory?.extentHeight;
    if (heightPt === undefined || seen.has(drawing.drawingNodeId)) return;
    seen.add(drawing.drawingNodeId);
    const part = partOfNodeId(surface.session, drawing.drawingNodeId);
    if (part) heights.push({ partName: part.name, pictId: drawing.drawingNodeId, heightPt });
  });
  return heights;
}

/**
 * What the pages add to a save. A document whose layout is not final yet adds nothing: its
 * authored heights stay.
 */
export function surfacePreparedSave(surface: PaginatedSurface): PreparedSave {
  return {
    textboxHeights: (finalLayout.get(surface)?.() ?? true) ? laidOutTextboxHeights(surface) : [],
  };
}
