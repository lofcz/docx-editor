// The room that a page keeps for its text beside footnotes.

/**
 * Minimum body band (points) retained when computing footnote bottom reserves.
 *
 * Reserving the full content column would shrink body flow to 1pt and chase blank
 * sheets as every reference line fails to land. Oversized notes split/continue into
 * the shared overflow budget instead of evacuating the referencing page.
 */
export const MIN_FOOTNOTE_BODY_BAND_PT = 14;

/**
 * The tallest footnote stack a page can host beside the minimum body band. ONE formula:
 * the eviction guard ("could this note fit whole on a page?") and the hold-out's
 * oversized-note test must be exact complements, or a note is neither evicted nor held
 * out and the reflow loop orbits.
 */
export function noteColumnBudgetPt(contentHeight: number, separatorHeight: number): number {
  return Math.max(0, contentHeight - MIN_FOOTNOTE_BODY_BAND_PT - separatorHeight);
}
