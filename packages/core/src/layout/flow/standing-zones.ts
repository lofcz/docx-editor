// What stands on a sheet before its text: pictures, frames and tables of the header and footer that
// body text runs around (`wp:wrapSquare` and its kin, ECMA-376 Part 1, 20.4.2.17; `w:tblpPr`,
// 17.4.57). They never move, and every page with the same header, sides and room has the same.

import { exclusionLayoutToken, type ExclusionZone } from '../drawing-exclusion.ts';
import { hasFurnitureDrawingExclusions } from '../furniture-drawing-exclusion.ts';
import type { PageGeometry } from '../page-geometry.ts';
import type { PageContentInsets, PageFurniture } from '../page-furniture-insets.ts';
import { createSectionPageFurniture } from '../section-page-furniture.ts';

const NONE: readonly ExclusionZone[] = Object.freeze([]);

export interface StandingPlace {
  readonly furniture: PageFurniture;
  /** The geometry of the section, with both sides of facing pages. */
  readonly geometry: PageGeometry;
  readonly headerDistance: number;
  readonly footerDistance: number;
  /** The first sheet of the section, or a later one. */
  readonly index: 0 | 1;
  /** The room of the text on the sheet. Zones are relative to its corner. */
  readonly insets: PageContentInsets;
}

/** Whether a displayed number and a sheet are odd. */
export interface Sides {
  readonly number: 0 | 1;
  readonly sheet: 0 | 1;
}

const known = new WeakMap<PageFurniture, Map<string, readonly ExclusionZone[]>>();

/** The zones of a page. Pages that show the same header in the same room share them. */
export function standingZones(place: StandingPlace, sides: Sides): readonly ExclusionZone[] {
  const { furniture, geometry, headerDistance, footerDistance, index, insets } = place;
  if (!hasFurnitureDrawingExclusions(furniture)) return NONE;
  let zones = known.get(furniture);
  if (!zones) known.set(furniture, (zones = new Map()));
  const key = JSON.stringify([geometry, headerDistance, footerDistance, index, insets, sides]);
  let own = zones.get(key);
  if (!own) {
    const { left, right } = geometry.margin;
    // Only odd or even counts, so a number of that kind stands for all of them.
    const [number, sheet] = [4 - sides.number, 4 - sides.sheet];
    own = createSectionPageFurniture({
      furniture,
      geometry,
      headerDistance,
      footerDistance,
      pageIndexStart: sheet - 1 - index,
      pageNumberStart: number - index,
      contentWidth: geometry.width - left - right,
      insetsFor: () => insets,
      completedPages: [],
    }).furnitureZonesFor(index);
    zones.set(key, own);
  }
  return own;
}

/** Which of the sides the zones depend on. */
export function sidesRead(place: StandingPlace, sides: Sides): Partial<Record<keyof Sides, true>> {
  if (!hasFurnitureDrawingExclusions(place.furniture)) return {};
  const token = (own: Sides): string => exclusionLayoutToken(standingZones(place, own));
  const now = token(sides);
  const other = (side: 0 | 1): 0 | 1 => (side === 0 ? 1 : 0);
  return {
    ...(token({ ...sides, number: other(sides.number) }) === now ? {} : { number: true }),
    ...(token({ ...sides, sheet: other(sides.sheet) }) === now ? {} : { sheet: true }),
  };
}
