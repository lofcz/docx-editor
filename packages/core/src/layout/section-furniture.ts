// The header and footer stories of a section, and whether a section without text has a sheet.

import { withFurniturePageCount } from './furniture-page-count.ts';
import type { PageFurniture } from './page-furniture-insets.ts';
import type { DocumentSection } from './section-properties.ts';
import type { SemanticLayoutOptions } from './semantic-layout-options.ts';

/** Without furniture for each section, the options hold that of the last one. */
export function furnitureForSection(
  options: SemanticLayoutOptions,
  sectionIndex: number,
  sectionCount: number
): PageFurniture | undefined {
  const count = options.furniturePageCount;
  if (options.sectionFurniture)
    return withFurniturePageCount(options.sectionFurniture[sectionIndex], count);
  if (sectionIndex === sectionCount - 1) return withFurniturePageCount(options.furniture, count);
  return undefined;
}

/**
 * Whether an empty section still needs its own sheet.
 *
 * Default/`nextPage`/`evenPage`/`oddPage` start on a new page even with no body blocks: that
 * sheet carries the section's geometry and furniture, after any parity sheet in front of it.
 * `continuous` shares the previous sheet, so an empty continuous section must not manufacture
 * a page.
 */
export function emptySectionNeedsBlankPage(
  breakType: DocumentSection['properties']['breakType']
): boolean {
  return breakType !== 'continuous';
}
