// Header and footer heights under the document's page count.
//
// NUMPAGES (ECMA-376 Part 1 §17.16.5.42) can wrap a header or footer onto another
// line (w:hdr and w:ftr, CT_HdrFtr, §§17.10.4 and 17.10.3). The body reserves
// space for that line beyond w:pgMar (CT_PageMar, §17.6.11). Always measure the
// saved result first. At a digit boundary, both nine pages with a short footer
// and ten with a tall footer can fit the same text. Starting with the previous
// count would make the answer depend on the edit history.

import { storyNeedsPageFields } from './field-page-furniture.ts';
import type { HeaderFooterStoryLayout } from './hf-layout.ts';
import type { PageFurniture } from './page-furniture-insets.ts';

/** The page furniture of a pass that knows the document's page count. */
export interface CountedPageFurniture extends PageFurniture {
  /** The page count a first pass found; the stories' page fields show it. */
  readonly pageCount?: number;
}

/** `furniture` for a pass that lays out its stories under `pageCount`. */
export function withFurniturePageCount<Furniture extends PageFurniture>(
  furniture: Furniture | undefined,
  pageCount: number | undefined
): Furniture | undefined {
  if (!furniture || pageCount === undefined) return furniture;
  return { ...furniture, pageCount };
}

/** Whether a story's height can follow the page count: section counts and parity stay out. */
export function heightFollowsPageCount(story: HeaderFooterStoryLayout): boolean {
  const needs = story.pageFieldNeeds;
  return needs.hasNumPages && !needs.hasSectionPages && needs.hasPageParity !== true;
}

/** The height `story` reserves on the page that shows `pageNumber`. */
export function furnitureStoryHeight(
  story: HeaderFooterStoryLayout,
  pageNumber: number,
  pageCount: number | undefined
): number {
  if (pageCount === undefined || !heightFollowsPageCount(story)) return story.flowHeight;
  return story.withPageContext({ pageNumber, pageCount }).flowHeight;
}

/** Whether the height of `story` on a page can depend on that page's number. */
export function furnitureHeightFollowsPage(
  story: HeaderFooterStoryLayout | undefined,
  pageCount: number | undefined
): boolean {
  return (
    pageCount !== undefined &&
    story !== undefined &&
    heightFollowsPageCount(story) &&
    storyNeedsPageFields(story.pageFieldNeeds) &&
    story.pageFieldNeeds.hasPage
  );
}
