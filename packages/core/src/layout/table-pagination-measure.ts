// A w:tblpPr table (CT_TblPPr, ECMA-376 Part 1 §17.4.57) needs the
// height of the whole table, but only the opening needs the line positions.
import type { TableRowFragmentRecord } from './semantic-records.ts';
import type { SemanticTableStructure } from './semantic-table.ts';
import { measuringFlowDeps } from './table-probe-deps.ts';
import {
  createTableBorderOwnershipBudget,
  createTableVMergeResolveBudget,
  layoutRowFragment,
  type TableFlowDeps,
} from './semantic-table-layout.ts';
import { placeTableRows } from './table-unpaginated-layout.ts';

// A nested w:tr (CT_Row, §17.4.78) cannot split. Vertical alignment
// translates its contents without changing any row or line heights.
export function tallestRowPiece(row: TableRowFragmentRecord): number {
  let height = -Infinity;
  for (const cell of row.cells) {
    for (const block of cell.blocks) {
      if (block.kind === 'table') {
        for (const nested of block.rows) {
          height = Math.max(height, nested.box.height, tallestRowPiece(nested));
        }
      } else {
        for (const line of block.lines) height = Math.max(height, line.box.height);
      }
    }
  }
  return height;
}

/** Page breaks need no paint borders, row ordinals or column hit targets. */
export function measureTableForPagination(
  structure: SemanticTableStructure,
  source: TableFlowDeps,
  room?: number
) {
  const { rows, columnWidthsPt, cellSpacingPt } = structure;
  const deps: TableFlowDeps = {
    ...measuringFlowDeps(source, false),
    onCellBreakKey: undefined,
    borderOwnershipBudget: createTableBorderOwnershipBudget(),
    vMergeResolveBudget: createTableVMergeResolveBudget(),
  };
  const first = room === undefined ? -1 : rows.findIndex((row) => !row.isHeader);
  let tallest = -Infinity;

  // Keep the w:tblHeader prefix (CT_OnOff, §17.4.49), the first body row
  // and the entire row containing the cut. Never end the opening inside a
  // w:vMerge (CT_VMerge, §17.4.84). Its last cell can move the first line.
  function measureRest(index: number, top: number): number | undefined {
    if (
      first < 0 ||
      index <= first ||
      room === undefined ||
      !(top > room + 0.001) ||
      rows[index]!.cells.some((cell) => cell.vMergeContinue)
    )
      return;
    for (let i = index; i < rows.length; i++) {
      const placed = layoutRowFragment(
        rows[i]!,
        columnWidthsPt,
        0,
        top,
        false,
        0,
        deps,
        cellSpacingPt
      );
      tallest = Math.max(tallest, tallestRowPiece(placed.record));
      top = placed.bottom;
    }
    return top;
  }

  const result = placeTableRows(
    structure,
    0,
    0,
    0,
    deps,
    'pagination',
    undefined,
    Infinity,
    room === undefined ? undefined : measureRest
  );
  return { rows: result.rows, box: { height: result.bottom }, tallest };
}
