// Page-anchored floating tables at the start of a continuous section.
import type { PageGeometry } from './semantic-records.ts';

/**
 * Whether two sections could occupy one sheet: identical page box (size / orientation).
 *
 * A sheet has ONE size. Layout honours `continuous` by continuing the column on the current
 * page; a continuous break that also changes paper size or orientation starts a new page.
 * Mid-page margin / header-distance changes stay on the sheet: the continued section takes
 * its own side margins below the resumed cursor (`continued-section-origin.ts`), and the host
 * sheet keeps its furniture.
 */
export function samePageSize(a: PageGeometry, b: PageGeometry): boolean {
  return a.width === b.width && a.height === b.height;
}

