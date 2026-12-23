import { indexInlineDrawingProjectionsInPart } from '../store/package/drawing-projection.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import {
  exclusionZoneFromAnchoredDrawing,
  localizeExclusionZones,
  type ExclusionZone,
} from './drawing-exclusion.ts';
import { furnitureTableZones, storyHasFloatingTable } from './furniture-table-exclusion.ts';
import { headerFooterAnchoredDrawingOrigin } from './header-footer-drawing-origin.ts';
import type { PageFurniture } from './page-furniture-insets.ts';
import { markedFloatsOf } from './turned-float-layout.ts';
import type { AnchoredDrawingRecord } from './drawing-layout.ts';
import type { PageRecord } from './semantic-records.ts';

const projectionsByPart = new WeakMap<
  OoxmlPart,
  ReturnType<typeof indexInlineDrawingProjectionsInPart>
>();

// Keep this check aligned with `exclusionZoneFromAnchoredDrawing`.
const wraps = (drawing: AnchoredDrawingRecord): boolean =>
  !['inline', 'behind', 'inFront'].includes(drawing.wrap);

function anyFurnitureDrawing(
  furniture: PageFurniture | undefined,
  test: (drawing: AnchoredDrawingRecord) => boolean
): boolean {
  if (!furniture) return false;
  for (const stories of [furniture.headers, furniture.footers])
    for (const story of stories.values()) if (story.anchoredDrawings?.some(test)) return true;
  return false;
}

/** Whether any header or footer variant wraps body text, with a drawing or a floating table. */
export function hasFurnitureDrawingExclusions(furniture: PageFurniture | undefined): boolean {
  if (!furniture) return false;
  for (const stories of [furniture.headers, furniture.footers])
    for (const story of stories.values()) if (storyHasFloatingTable(story)) return true;
  return anyFurnitureDrawing(furniture, wraps);
}

export function furnitureDrawingExclusionsForPage(
  page: Pick<PageRecord, 'header' | 'footer' | 'box' | 'contentBox'>
): readonly ExclusionZone[] {
  const added: ExclusionZone[] = [];
  for (const story of [page.header, page.footer]) {
    if (!story?.part) continue;
    // A floating table in the story wraps body text as a floating body table does.
    added.push(...furnitureTableZones(story, page.contentBox));
    if (!story.anchoredDrawings?.length) continue;
    // The projections the story laid out with know how its turned floats lay out
    // (`turned-float-layout.ts`); the part index alone cannot read the compatibility mode.
    let projections = markedFloatsOf(story.part) ?? projectionsByPart.get(story.part);
    if (!projections) {
      projections = indexInlineDrawingProjectionsInPart(story.part);
      projectionsByPart.set(story.part, projections);
    }
    for (const drawing of story.anchoredDrawings) {
      const projection = projections.get(drawing.drawingNodeId);
      if (!projection) continue;
      const zone = exclusionZoneFromAnchoredDrawing({
        drawing,
        projection,
        sourceOrder: -1,
        contentLeft: 0,
        contentRight: page.contentBox.width,
      });
      if (!zone) continue;
      const origin = headerFooterAnchoredDrawingOrigin(drawing, story.box, page.box);
      const [localized] = localizeExclusionZones(
        [zone],
        drawing.x - origin.x + page.contentBox.x,
        drawing.y - origin.y + page.contentBox.y,
        { left: 0, right: page.contentBox.width }
      );
      if (
        !localized ||
        localized.verticalBand.y >= page.contentBox.height ||
        localized.verticalBand.y + localized.verticalBand.height <= 0
      )
        continue;
      added.push(
        Object.freeze({
          ...localized,
          sourceKind: 'furniture',
          furnitureSource: Object.freeze({
            partName: story.partName,
            kind: 'drawing' as const,
            nodeId: drawing.drawingNodeId,
          }),
          drawingNodeId: `${story.partName}:${drawing.drawingNodeId}`,
          anchorParagraphId: `${story.partName}:${drawing.anchorParagraphId}`,
        })
      );
    }
  }
  return Object.freeze(added);
}
