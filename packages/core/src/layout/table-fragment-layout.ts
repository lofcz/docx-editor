import type { TableFragmentRecord, TableRowFragmentRecord } from './semantic-records.ts';
import type { SemanticTableRow, SemanticTableStructure } from './semantic-table.ts';
import { annotateTableFragmentGeometry } from './semantic-table-interaction.ts';
import { closingCellSpacingPt, sumCols } from './table-cell-spacing.ts';
import type { CellContentInsets } from './table-cell-geometry.ts';
import { firstRowContentDeps } from './table-fragment-content-insets.ts';
import { finalizeTableRows } from './table-fragment-finalize.ts';
import type { TableFlowDeps } from './semantic-table-layout.ts';

export type LayoutRowFragmentFn = (
  row: SemanticTableRow,
  columnWidthsPt: readonly number[],
  left: number,
  top: number,
  isHeaderRepeat: boolean,
  depth: number,
  deps: TableFlowDeps,
  cellSpacingPt?: number
) => { readonly record: TableRowFragmentRecord; readonly bottom: number };

/** Lay out every row of a structure (no pagination) and finalize merges/borders. */
export function layoutTableFragmentWithRowPlacer(
  structure: SemanticTableStructure,
  left: number,
  top: number,
  fragmentIndex: number,
  tableId: string,
  depth: number,
  deps: TableFlowDeps,
  placeRow: LayoutRowFragmentFn,
  isHeaderRepeat: (row: SemanticTableRow) => boolean = () => false
): { readonly fragment: TableFragmentRecord; readonly bottom: number } {
  const rawRows: TableRowFragmentRecord[] = [];
  const occurrenceInsets = new Map<
    TableRowFragmentRecord,
    ReadonlyMap<string, CellContentInsets>
  >();
  let y = top;
  for (const [index, row] of structure.rows.entries()) {
    const rowDeps = index === 0 ? firstRowContentDeps(structure, row, deps) : deps;
    const placed = placeRow(
      row,
      structure.columnWidthsPt,
      left,
      y,
      isHeaderRepeat(row),
      depth,
      rowDeps,
      structure.cellSpacingPt
    );
    rawRows.push(placed.record);
    if (rowDeps.cellContentInsets) occurrenceInsets.set(placed.record, rowDeps.cellContentInsets);
    y = placed.bottom;
  }
  y += closingCellSpacingPt(structure);
  const rows = finalizeTableRows(
    rawRows,
    structure,
    structure.rows,
    deps.borderOwnershipBudget,
    deps.vMergeResolveBudget,
    undefined,
    undefined,
    undefined,
    occurrenceInsets
  );
  const width = sumCols(structure.columnWidthsPt, 0, structure.columnWidthsPt.length);
  const rowOrdinals = new Map<string, number>();
  return {
    fragment: annotateTableFragmentGeometry(
      {
        kind: 'table',
        id: `${tableId}#f${fragmentIndex}`,
        tableId,
        fragmentIndex,
        rows,
        box: { x: left, y: top, width, height: y - top },
      },
      structure.columnWidthsPt,
      depth,
      rowOrdinals
    ),
    bottom: y,
  };
}
