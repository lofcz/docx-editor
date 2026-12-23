// Which sections today's driver still lays out, and why. It goes with `legacy-routes.ts`.

import type { SectionFeatures } from '../section-features.ts';
import type { BlockLayoutOptions } from '../semantic-layout-options.ts';
import type { LegacyFlowFeature } from './legacy-routes.ts';

export interface RoutedSection {
  readonly options: BlockLayoutOptions;
  readonly features: SectionFeatures;
  /** Bare marks in front of a recorded page break. */
  readonly savedMarks: number;
  readonly columns: number;
  /** Text wraps around something in the header, the footer or an earlier part of the sheet. */
  readonly wrapsFurniture: boolean;
  /** Pages of the section have text areas of different heights. */
  readonly heightsDiffer: boolean;
}

/** The first feature of the section that the page flow does not lay out yet, or null. */
export function legacyFeatureOf(section: RoutedSection): LegacyFlowFeature | null {
  const { options, features, savedMarks, columns, wrapsFurniture, heightsDiffer } = section;
  if (options.pageIndexStart !== undefined || savedMarks > 0 || features.sectionMarks > 0)
    return 'sections';
  if (columns > 1) return 'columns';
  if (options.pageBottomReserves?.size || features.notes > 0) return 'footnotes';
  if (heightsDiffer || options.geometry.evenPageMargin) return 'headers';
  if (features.floatingTables > 0) return 'positioned-tables';
  if (features.anchors > 0 || wrapsFurniture || options.drawingExclusionZonesByPage?.size)
    return 'anchored-drawings';
  if (features.frames > 0 || options.disabledParagraphFrameIds?.size) return 'frames';
  return null;
}
