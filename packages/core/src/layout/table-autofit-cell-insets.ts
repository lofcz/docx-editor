import { sharedCellContentInsets, widenedCellContentInsets } from './cell-content-insets-memo.ts';
import type { SemanticTableCell } from './semantic-table.ts';

/**
 * The cell's horizontal insets after widening. A narrow table may share its grid lines or
 * keep legacy content alignment, and widening can end either; the larger insets of the two
 * geometries keep the word that widened the column whole in both.
 */
export function widenedCellInsets(
  cell: SemanticTableCell,
  collapsed: boolean,
  current: { readonly left: number; readonly right: number },
  /** A flag-free copy from the same row, retained for width-dependent side-rule retargeting. */
  widenedCell?: SemanticTableCell
) {
  if (!cell.centeredSideRules && !cell.legacyContentAlignment) return current;
  const fullStroke =
    widenedCell && !widenedCell.legacyContentAlignment && !widenedCell.centeredSideRules
      ? sharedCellContentInsets(widenedCell, collapsed)
      : widenedCellContentInsets(cell, collapsed);
  return {
    left: Math.max(current.left, fullStroke.left),
    right: Math.max(current.right, fullStroke.right),
  };
}
