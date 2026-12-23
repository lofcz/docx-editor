// How far a raised text-anchored table pushes the lines before its anchor on its page.
//
// A text-anchored table with a negative `w:tblpY` that leaves no passage beside it moves the
// earlier lines it covers below it (`reachesEarlierLines` zones). The anchor follows them, but
// the table keeps the place its anchor had before the move: its top is the anchor top minus
// this push, plus the offset. The first earlier line the band pushes sets the push; the lines
// after it follow without a skip of their own. A table of the same anchor that comes after the
// pushing one in source order is placed after the move and takes no push.
//
// The zones come from the previous pass, so the push is measured in the pass it applies to and
// an edit above the table moves the table with its text. When the moved lines would carry the
// anchor off the page, the anchor's band pricing (`coveredLinesAnchorBand`) sends the anchor and
// its table to the next page first, so no zone is left behind on this one.

import type { ExclusionZone } from './drawing-exclusion.ts';
import { positionedTablesByAnchor, type PositionedTableAnchor } from './table-float-position.ts';

const TOUCH = 0.01;
const ONE_TWIP_PT = 1 / 20;

/**
 * Whether a text-anchored table the previous pass placed beside `anchorId` keeps that place while
 * its anchor moves on to the next column or page: the anchor's first line fits where it stood
 * before the table moved anything (`overrun`, how far it now misses the bottom, is no more than
 * the push), so the table's band is what pushed it out. A page- or margin-positioned
 * table (w:tblpPr, CT_TblPPr, ECMA-376 Part 1 §17.4.57) stays when the preceding
 * content fits below its band in single-column flow (see `coveredLinesAnchorBand`).
 */
export function ownTableStaysForAnchor(
  zones: readonly ExclusionZone[],
  anchorId: string,
  at: {
    /** The column being filled in a multi-column section. */
    readonly column: number | undefined;
    readonly keepWhole: boolean;
    /** How far the raised tables of `anchorId` pushed the earlier lines on this page. */
    readonly pushed: number;
    readonly positionedTables: readonly PositionedTableAnchor[];
    readonly cursorY: number;
    readonly extent: number;
    readonly bottom: number;
  }
): boolean {
  return zones.some((zone) => {
    if (zone.sourceKind !== 'table' || zone.anchorParagraphId !== anchorId) return false;
    if (!zone.pageFramedBand) {
      // w:doNotBreakWrappedTables (CT_OnOff, ECMA-376 Part 4 §14.8.3.10)
      // keeps a w:tblpPr table (CT_TblPPr, Part 1 §17.4.57) on one page.
      // When earlier content moves its anchor below the previous table top,
      // that old band no longer proves the table pushed its own anchor out.
      // An authored w:tblpY of zero puts the table one twip above the anchor.
      if (
        at.keepWhole &&
        !zone.reachesEarlierLines &&
        !zone.wrapsEarlierLines &&
        !zone.continuedTablePart &&
        at.cursorY - at.pushed > zone.y + ONE_TWIP_PT + TOUCH
      )
        return false;
      const overrun = at.cursorY + at.extent - at.bottom;
      return (at.column === undefined || zone.columnIndex === at.column) && overrun <= at.pushed;
    }
    const band = zone.verticalBand;
    return (
      at.column === undefined &&
      zone.input.mode === 'topAndBottom' &&
      !zone.continuedTablePart &&
      at.cursorY <= at.bottom &&
      at.cursorY >= band.y + band.height - TOUCH &&
      positionedTablesByAnchor(at.positionedTables).get(anchorId)?.length === 1
    );
  });
}
