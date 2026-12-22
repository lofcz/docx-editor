// Table region selection (cell, row, column, whole table) and the whole-table Backspace
// deletion. Selecting plans no ops, so it is allowed while viewing.

import type { EditorCommand } from '@docx-editor.dev/core/contracts/editor';
import {
  cellAddressAt,
  cellSelectionBetween,
  coversWholeTable,
  tableBandCellSelection,
  tableContextAt,
  wholeTableCellSelection,
  type CellSelection,
} from '../layout/semantic-cell-selection.ts';
import type { SemanticPosition } from '../layout/semantic-interaction.ts';
import type { SemanticLayout } from '../layout/semantic-records.ts';
import type { OoxmlNode, OoxmlPart, OoxmlTableCellNode } from '../store/package/ooxml-tree.ts';
import { paragraphTextOf, validateTreeOp } from '../store/store/tree-ops.ts';
import type { TreeDocOp } from '../store/store/tree-op-types.ts';
import { readEditableTableTopology } from '../store/store/tree-op-table-topology.ts';
import { wmlChildNamed } from '../store/store/tree-op-table-shared.ts';
import type { SurfaceEditingMode } from './paginated-surface-contract.ts';
import type { TableCommandPlan, TableCommandPlannerInput } from './table-command-plan.ts';

type SelectTableRegion = Extract<EditorCommand, { type: 'selectTableRegion' }>;

const NON_EMPTY_INLINE_NAMES = new Set([
  'drawing',
  'pict',
  'object',
  'oMath',
  'oMathPara',
  'br',
  'cr',
  'tab',
  'sym',
  'fldChar',
  'instrText',
  'footnoteReference',
  'endnoteReference',
  'sdt',
  'hyperlink',
]);

function hasNonEmptyInline(node: OoxmlNode): boolean {
  if (node.kind === 'textValue') return node.value.length > 0;
  if ('localName' in node && node.localName === 'pPr') return false;
  if ('localName' in node && NON_EMPTY_INLINE_NAMES.has(node.localName)) return true;
  if ('children' in node && Array.isArray(node.children)) {
    return node.children.some((child) => hasNonEmptyInline(child));
  }
  return false;
}

function cellBlockChildren(cell: OoxmlTableCellNode): readonly OoxmlNode[] {
  return cell.children.filter((child) => !('localName' in child && child.localName === 'tcPr'));
}

function isEmptyCell(part: OoxmlPart, cell: OoxmlTableCellNode): boolean {
  const tcPr = wmlChildNamed(cell, 'tcPr');
  if (tcPr && wmlChildNamed(tcPr, 'vMerge')) return false;
  const blocks = cellBlockChildren(cell);
  if (blocks.length !== 1) return false;
  const only = blocks[0]!;
  if (only.kind !== 'paragraph') return false;
  if ((paragraphTextOf(part, only.id) ?? '').length > 0) return false;
  return !hasNonEmptyInline(only);
}

export function planSelectTableRegion(
  input: TableCommandPlannerInput,
  command: SelectTableRegion
): TableCommandPlan {
  const tableId =
    input.cellSelection?.tableId ??
    tableContextAt(input.layout, input.selection.head.paragraphId)?.tableId;
  const outside = {
    ok: false,
    code: 'unsupported',
    reason: 'the selection is not inside a table',
  } as const;
  if (tableId === undefined) return outside;
  if (command.region === 'table') {
    const cells = wholeTableCellSelection(input.layout, tableId);
    return cells ? { ok: true, ops: [], selection: { kind: 'selectCells', cells } } : outside;
  }
  const current = input.cellSelection ?? cellsOfRange(input, tableId);
  if (!current) return outside;
  const region: string = command.region;
  if (region !== 'cell' && region !== 'row' && region !== 'column')
    return { ok: false, code: 'invalidArgs', reason: `unknown table region ${region}` };
  const cells =
    region === 'cell'
      ? withoutRowEnds(current)
      : tableBandCellSelection(input.layout, tableId, current, region);
  return cells ? { ok: true, ops: [], selection: { kind: 'selectCells', cells } } : outside;
}

/** The same cells, selected as cells, without their row ends. */
function withoutRowEnds(cells: CellSelection): CellSelection {
  if (!cells.selectedAsRows) return cells;
  const { selectedAsRows: _rowEnds, ...rest } = cells;
  return rest;
}

/**
 * The cells that a text range touches in the table of its head: the rectangle between the
 * cells of its two ends. An anchor outside that table counts as the head's cell.
 */
function cellsOfRange(input: TableCommandPlannerInput, tableId: string): CellSelection | null {
  const head = cellAddressAt(input.layout, input.selection.head.paragraphId);
  if (!head || head.tableId !== tableId) return null;
  const anchor = cellAddressAt(input.layout, input.selection.anchor.paragraphId);
  return cellSelectionBetween(input.layout, anchor?.tableId === tableId ? anchor : head, head);
}

/**
 * Backspace on a whole-table selection deletes the table; Delete only empties its cells.
 * Suggesting keeps the tracked strike of the cell text, because deleting a table has no tracked form.
 */
export function wholeTableDeletionPlan(
  layout: SemanticLayout,
  cellSelection: CellSelection | null,
  mode: SurfaceEditingMode
): TableCommandPlan | null {
  if (
    mode === 'suggest' ||
    mode === 'view' ||
    !cellSelection ||
    !coversWholeTable(layout, cellSelection)
  )
    return null;
  return {
    ok: true,
    ops: [{ op: 'deleteBlock', blockId: cellSelection.tableId }],
    selection: { kind: 'adoptCommittedCaret' },
  };
}

/**
 * Backspace on a whole-table or full-row selection deletes the table or rows (w:tbl §17.4.37,
 * w:tr §17.4.78); Delete only empties cells. Suggesting keeps tracked strikes.
 */
export function tableSelectionBackspacePlan(
  part: OoxmlPart,
  layout: SemanticLayout,
  cellSelection: CellSelection | null,
  mode: SurfaceEditingMode,
  controlRefusal?: (tableId: string) => string | null
): TableCommandPlan | null {
  return (
    wholeTableDeletionPlan(layout, cellSelection, mode) ??
    selectedRowsDeletionPlan(part, layout, cellSelection, mode, controlRefusal)
  );
}
export function selectedRowsDeletionPlan(
  part: OoxmlPart,
  layout: SemanticLayout,
  cellSelection: CellSelection | null,
  mode: SurfaceEditingMode,
  controlRefusal?: (tableId: string) => string | null
): TableCommandPlan | null {
  if (mode !== 'edit' || !cellSelection || coversWholeTable(layout, cellSelection)) return null;
  if (controlRefusal?.(cellSelection.tableId) != null) return null;
  const whole = wholeTableCellSelection(layout, cellSelection.tableId);
  if (!whole) return null;
  if (cellSelection.columns.from !== 0 || cellSelection.columns.to !== whole.columns.to)
    return null;
  const topo = readEditableTableTopology(part.root, cellSelection.tableId);
  if (!topo.ok) return null;
  const rowIds: string[] = [];
  for (let row = cellSelection.rows.from; row <= cellSelection.rows.to; row += 1) {
    const entry = topo.topology.rows[row];
    if (entry) rowIds.push(entry.row.id);
  }
  if (rowIds.length === 0 || rowIds.length >= topo.topology.rows.length) return null;
  const ops: TreeDocOp[] = rowIds.map((rowId, index) => ({
    op: 'deleteTableRow',
    tableId: cellSelection.tableId,
    rowId,
    ...(index === 0 && cellSelection.cellIds[0]
      ? { referenceCellId: cellSelection.cellIds[0] }
      : {}),
  }));
  for (const op of ops) {
    if (validateTreeOp(part, op)) return null;
  }
  return { ok: true, ops, selection: { kind: 'adoptCommittedCaret' } };
}

/**
 * Backspace at offset 0 of a cell paragraph in a completely empty row (w:tr, CT_Row,
 * ECMA-376 Part 1 §17.4.78) removes that empty row (or the table when it is the final row).
 */
export function emptyTableRowDeletionPlan(
  part: OoxmlPart,
  layout: SemanticLayout,
  position: SemanticPosition,
  mode: SurfaceEditingMode,
  controlRefusal?: (tableId: string) => string | null
): TableCommandPlan | null {
  if (mode !== 'edit' || position.offset !== 0) return null;
  const context = tableContextAt(layout, position.paragraphId);
  if (!context || controlRefusal?.(context.tableId) != null) return null;
  const topo = readEditableTableTopology(part.root, context.tableId);
  if (!topo.ok) return null;
  let matchedRow: (typeof topo.topology.rows)[number] | null = null;
  let matchedCell: OoxmlTableCellNode | null = null;
  for (const entry of topo.topology.rows) {
    for (const cell of entry.cells) {
      const firstBlock = cellBlockChildren(cell)[0];
      if (firstBlock?.kind === 'paragraph' && firstBlock.id === position.paragraphId) {
        matchedRow = entry;
        matchedCell = cell;
        break;
      }
    }
    if (matchedRow) break;
  }
  if (!matchedRow || !matchedCell) return null;
  if (!matchedRow.cells.every((cell) => isEmptyCell(part, cell))) return null;
  const op: TreeDocOp =
    topo.topology.rows.length <= 1
      ? { op: 'deleteBlock', blockId: context.tableId }
      : {
          op: 'deleteTableRow',
          tableId: context.tableId,
          rowId: matchedRow.row.id,
          referenceCellId: matchedCell.id,
        };
  if (validateTreeOp(part, op)) return null;
  return { ok: true, ops: [op], selection: { kind: 'adoptCommittedCaret' } };
}
