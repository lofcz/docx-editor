import type { SemanticTableCell, SemanticTableRow } from './semantic-table.ts';
import type { TableCellFragmentRecord, TableRowFragmentRecord } from './semantic-records.ts';

// Keep the resolved margin through fragment copies without adding a public layout field.
const bottomMargin = Symbol('row-bottom-margin');
const resizeBorder = Symbol('row-resize-border');
type MarginFields = { readonly [bottomMargin]?: number; readonly [resizeBorder]?: number };

export function rowMarginFields(bottom: number | undefined): MarginFields {
  return bottom ? { [bottomMargin]: bottom } : {};
}

function bottomOf(row: SemanticTableRow | TableRowFragmentRecord): number {
  return (row as MarginFields)[bottomMargin] ?? 0;
}

// A row reused on a different page can gain or lose an opening or closing rule.
export function rowResizeBorderFields(row: TableRowFragmentRecord, pt: number) {
  return pt || (row as MarginFields)[resizeBorder] ? { [resizeBorder]: pt } : undefined;
}

// An exact w:trHeight (CT_Height, ECMA-376 Part 1 §17.4.80) excludes the largest
// w:bottom (CT_TblWidth, §§17.4.2, 17.4.5). Layout adds it back after the drag.
// Use the resolved w:tcMar (CT_TcMar, §17.4.68) or w:tblCellMar (CT_TblCellMar, §17.4.42).
export function rowHeightForResizePt(row: TableRowFragmentRecord): number {
  return row.box.height - bottomOf(row) - ((row as MarginFields)[resizeBorder] ?? 0);
}

/** The authored row facts every fragment of the row carries: its revision, gap fill and frame. */
export function authoredRowFields(
  row: SemanticTableRow
): Pick<
  TableRowFragmentRecord,
  | 'revisionKind'
  | 'revisionId'
  | 'revisionAuthor'
  | 'revisionDate'
  | 'changeSites'
  | 'spacingShading'
  | 'spacingFrame'
> {
  return {
    ...rowMarginFields(bottomOf(row)),
    ...(row.revisionKind ? { revisionKind: row.revisionKind } : {}),
    ...(row.revisionId !== undefined ? { revisionId: row.revisionId } : {}),
    ...(row.revisionAuthor !== undefined ? { revisionAuthor: row.revisionAuthor } : {}),
    ...(row.revisionDate !== undefined ? { revisionDate: row.revisionDate } : {}),
    ...(row.changeSites ? { changeSites: row.changeSites } : {}),
    ...(row.spacingShading ? { spacingShading: row.spacingShading } : {}),
    ...(row.spacingFrame ? { spacingFrame: row.spacingFrame } : {}),
  };
}

/** The fields a fresh placement gives a cell fragment, apart from its blocks and box. */
export function authoredCellFields(
  cell: SemanticTableCell
): Omit<TableCellFragmentRecord, 'blocks' | 'box' | 'borders'> {
  return {
    id: cell.id,
    ...(cell.revisionShading
      ? {
          revisionShading: cell.revisionShading,
          revisionShadingAuthor: cell.revisionShadingAuthor,
        }
      : {}),
    gridColumn: cell.gridColumn,
    ...(cell.logicalGridColumn === undefined ? {} : { logicalGridColumn: cell.logicalGridColumn }),
    ...(cell.gridColumnId ? { gridColumnId: cell.gridColumnId } : {}),
    ...(cell.resolvedGridColumn === undefined
      ? {}
      : {
          resolvedGridColumn: cell.resolvedGridColumn,
          resolvedGridSpan: cell.resolvedGridSpan,
          resolvedGridColumnCount: cell.resolvedGridColumnCount,
        }),
    ...(cell.lastGridColumnId ? { lastGridColumnId: cell.lastGridColumnId } : {}),
    vAlign: cell.vAlign,
    gridSpan: cell.gridSpan,
    vMergeContinue: cell.vMergeContinue,
    ...(cell.vMergeContinue ? { paintInert: true as const } : {}),
    rowSpan: 1,
    ...(cell.shading === undefined ? {} : { shading: cell.shading }),
    ...(cell.textDirection !== 'horizontal' ? { textDirection: cell.textDirection } : {}),
  };
}
