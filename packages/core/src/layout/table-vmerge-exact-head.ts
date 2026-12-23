// A row of exact height that starts a vertical merge (`w:vMerge`, CT_VMerge, ECMA-376 Part 1,
// 17.4.84) which does not fit the page.
//
// The rows of a merge hold its text together, and its last row grows for what is left
// (`table-vmerge-heights.ts`). A merge that does not fit the page is declined there, and its text
// then sizes the first row. A row of exact height (`w:trHeight`, 17.4.80) would clip that text,
// although a row of the merge can grow, and the text would stand on no page. So the height is the
// least one for such a row: it grows, and splits, as any other row that starts a merge. Where the
// last row is exact too, nothing of the merge grows, and the text is clipped as in one exact row.

import { measureRowHeight, type TableFlowDeps } from './semantic-table-layout.ts';
import type { SemanticTableRow, SemanticTableStructure } from './semantic-table.ts';
import type { RowVMergeLayoutOptions, VMergeRowHeights } from './table-vmerge-heights.ts';

const EPSILON = 0.001;

const grown = new WeakMap<SemanticTableRow, SemanticTableRow>();

export interface HeadRowPlace {
  readonly plan: VMergeRowHeights | null;
  /** The rows of the plan, and the place of the row among them. */
  readonly rows: readonly SemanticTableRow[];
  readonly index: number;
  /** The merges that were taken: their rows hold the text. */
  readonly taken: RowVMergeLayoutOptions | undefined;
  readonly structure: SemanticTableStructure;
  readonly left: number;
  readonly deps: TableFlowDeps;
}

/** The row that holds the text of its declined merges, or `row` when that has room elsewhere. */
export function rowForMergedText(
  row: SemanticTableRow,
  { plan, rows, index, taken, structure, left, deps }: HeadRowPlace
): SemanticTableRow {
  const { height } = row;
  // The rows above were placed for the height that an earlier merge gave this one.
  if (!plan || height.rule !== 'exact' || plan.heldFromAbove(index)) return row;
  const declined = new Set(
    plan
      .spansAt(index)
      .filter(
        ({ endRow, headCellId }) =>
          rows[endRow]!.height.rule !== 'exact' &&
          !taken?.detachedSpanHeightPtByCellId?.has(headCellId)
      )
      .map(({ headCellId }) => headCellId)
  );
  const cells = row.cells.filter(({ id }) => declined.has(id));
  if (cells.length === 0) return row;
  const text = { ...row, height: { rule: 'auto' as const }, cells };
  const { columnWidthsPt, cellSpacingPt } = structure;
  const needs = measureRowHeight(text, columnWidthsPt, left, 0, deps, cellSpacingPt);
  if (needs <= height.valuePt + EPSILON) return row;
  let leastHeight = grown.get(row);
  if (!leastHeight)
    grown.set(row, (leastHeight = { ...row, height: { ...height, rule: 'atLeast' } }));
  return leastHeight;
}
