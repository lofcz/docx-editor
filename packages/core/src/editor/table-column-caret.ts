// Where the caret goes when a column comes or goes.
//
// The store publishes a caret in the first row of the table: a column op names a column, not the
// row where the reader stands. In a table of many pages that row is far out of view, and the next
// letter would go there. So the caret stays in its own row and only changes the column.

import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import { paragraphIdsWithin } from '../store/store/tree-op-blocks.ts';
import { readMergeableTable } from '../store/store/tree-op-table-cell-shape.ts';

/** A place in the grid of a table after a command. */
export interface TableGridPlace {
  readonly tableId: string;
  readonly rowId: string;
  /** The grid column, from 0. Past the last one it is the last one. */
  readonly column: number;
}

/**
 * The first paragraph of the cell at a place of the grid. In a merged cell it is the paragraph that
 * shows. Null when the row has no cell there or the table has no readable grid.
 */
export function paragraphAtGridPlace(
  part: OoxmlPart,
  { tableId, rowId, column }: TableGridPlace
): string | null {
  const read = readMergeableTable(part, tableId);
  if (!read.ok) return null;
  const { index, topology } = read.table;
  const cells = index.byRow.get(topology.rows.findIndex(({ row }) => row.id === rowId));
  const at = Math.min(column, cells?.at(-1)?.endCol ?? 0);
  const cell = cells?.find(({ startCol, endCol }) => startCol <= at && endCol >= at);
  return cell ? (paragraphIdsWithin(cell.visualOwner.cell)[0] ?? null) : null;
}
