import { geometryOfSection, pageMarginSettingsFrom } from '../layout/index.ts';
import { verticalMarginInsets } from '../layout/page-body-margins.ts';
import { lineAtIndexedPosition } from '../layout/paragraph-lines.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import type { SelectedImageState } from '../contracts/editor.ts';

export function naturalExtentEmu(
  image: SelectedImageState
): { readonly cx: number; readonly cy: number } | null {
  if (!image.intrinsic) return null;
  const cx = Math.round((image.intrinsic.pixelWidth * 914_400) / image.intrinsic.dpiX);
  const cy = Math.round((image.intrinsic.pixelHeight * 914_400) / image.intrinsic.dpiY);
  if (!Number.isFinite(cx) || !Number.isFinite(cy) || cx <= 0 || cy <= 0) return null;
  return { cx, cy };
}

/**
 * The room for content at a position, in points: the height of the page's text, and the width of
 * the caret LINE's measure, not of the section box alone. A table cell or a text column is
 * narrower than the page, and layout hard-clips an inline drawing that overflows its box.
 * `geometryOfSection` carries layout's own degenerate-margins fallback, so a page whose margins
 * swallow it still fits against the box it actually paginates into.
 */
export function roomAt(
  surface: Pick<PaginatedSurface, 'sectionPropertiesAt' | 'session' | 'layout'>,
  paragraphId: string,
  offset: number
): { readonly widthPt: number; readonly heightPt: number } {
  const geometry = geometryOfSection(
    surface.sectionPropertiesAt(paragraphId),
    pageMarginSettingsFrom(surface.session.settingsRoot())
  );
  const contentWidth = geometry.width - geometry.margin.left - geometry.margin.right;
  const margins = verticalMarginInsets(geometry);
  const line = lineAtIndexedPosition(surface.layout(), paragraphId, offset);
  return {
    widthPt: line && line.box.width > 0 ? Math.min(line.box.width, contentWidth) : contentWidth,
    heightPt: geometry.height - margins.top - margins.bottom,
  };
}

/**
 * Scale a natural extent down to fit where the caret flows, preserving aspect ratio —
 * The insert behavior: an image that fits keeps its size, a wider or taller one lands at
 * the width of its cell, column, or page. Only ever shrinks.
 */
export function fitInsertExtent(
  surface: PaginatedSurface,
  paragraphId: string,
  offset: number,
  widthPoints: number,
  heightPoints: number
): { readonly widthPoints: number; readonly heightPoints: number } {
  const room = roomAt(surface, paragraphId, offset);
  const scale = Math.min(1, room.widthPt / widthPoints, room.heightPt / heightPoints);
  if (scale >= 1) return { widthPoints, heightPoints };
  // ONE shared scale, unrounded: independent per-axis rounding or floors distort an
  // extreme-aspect image (a hairline rule, a tall banner).
  return { widthPoints: widthPoints * scale, heightPoints: heightPoints * scale };
}
