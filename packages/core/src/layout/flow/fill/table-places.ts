// How far the cells of a row are placed, as the token says it and as the cell flow does.
//
// The token names blocks and model offsets. The cell flow counts blocks and keeps the lines that
// the page before broke, only to save work: the rest of a paragraph breaks the same from its
// offset. So a place says everything that the next page needs.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import type { SemanticTableRow } from '../../semantic-table.ts';
import { initialCellCursor, type CellPlaceCursor } from '../../table-cell-cursor.ts';
import type { FlowPlace, TableCellPlace } from '../flow-token.ts';

/** The rows of a table that stands in a cell. */
export type NestedRows = (table: OoxmlElement) => readonly SemanticTableRow[];

function cellPlace(
  { id, blocks }: SemanticTableRow['cells'][number],
  cursor: CellPlaceCursor,
  nested: NestedRows
): TableCellPlace {
  const block = blocks[cursor.blockIndex];
  const { startOffset, nestedTable, lineIndex, paragraphFragmentIndex } = cursor;
  const goesOn = block && (startOffset !== undefined || nestedTable !== undefined);
  const parts = nestedTable ? nestedTable.fragmentIndex : paragraphFragmentIndex;
  return {
    cell: id,
    at: block ? blockPlace(block, cursor, nested) : null,
    spaceAfter: block && !goesOn ? cursor.previousSpaceAfter : 0,
    ...(goesOn ? { above: { lines: nestedTable ? 0 : lineIndex, parts } } : {}),
  };
}

function blockPlace(
  block: OoxmlElement,
  { startOffset, nestedTable }: CellPlaceCursor,
  nested: NestedRows
): FlowPlace {
  if (!nestedTable) return { block: block.id, offset: startOffset ?? 0 };
  const row = nested(block)[nestedTable.nextRowIndex]!;
  const cells = nestedTable.rowCursors ? rowPlaces(row, nestedTable.rowCursors, nested) : [];
  return { block: block.id, offset: 0, row: { row: row.id, cells } };
}

export const rowPlaces = (
  row: SemanticTableRow,
  cursors: readonly CellPlaceCursor[],
  nested: NestedRows
): readonly TableCellPlace[] =>
  row.cells.map((cell, at) => cellPlace(cell, cursors[at] ?? initialCellCursor(), nested));

function cellCursor(
  { blocks }: SemanticTableRow['cells'][number],
  { at, spaceAfter, above: placed }: TableCellPlace,
  nested: NestedRows
): CellPlaceCursor {
  if (!at) return { ...initialCellCursor(), blockIndex: blocks.length };
  const blockIndex = blocks.findIndex(({ id }) => id === at.block);
  if (blockIndex < 0) return initialCellCursor();
  const above = blocks[blockIndex - 1];
  const place: CellPlaceCursor = {
    ...initialCellCursor(),
    blockIndex,
    previousSpaceAfter: spaceAfter,
    precededByEmittedTable: above?.kind === 'table' && nested(above).length > 0,
  };
  const { lines, parts } = placed ?? { lines: 1, parts: 1 };
  if (at.offset > 0)
    return { ...place, lineIndex: lines, startOffset: at.offset, paragraphFragmentIndex: parts };
  if (!at.row) return place;
  const rows = nested(blocks[blockIndex]!);
  const nextRowIndex = rows.findIndex(({ id }) => id === at.row!.row);
  if (nextRowIndex < 0) return place;
  const { cells } = at.row;
  return {
    ...place,
    nestedTable: {
      nextRowIndex,
      fragmentIndex: parts,
      ...(cells.length ? { rowCursors: rowCursors(rows[nextRowIndex]!, cells, nested) } : {}),
    },
  };
}

/** The cursors of a row that goes on from `places`. A cell without a place starts here. */
export function rowCursors(
  row: SemanticTableRow,
  places: readonly TableCellPlace[],
  nested: NestedRows
): readonly CellPlaceCursor[] {
  const known = new Map(places.map((place) => [place.cell, place]));
  return row.cells.map((cell) => {
    const place = known.get(cell.id);
    return place ? cellCursor(cell, place, nested) : initialCellCursor();
  });
}
