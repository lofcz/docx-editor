// The footnote references of a table row that a page just placed, and where their notes can start.
//
// A row takes part in the page as lines do: `NoteRoom.admit` is asked for each reference in
// order, and one 'move' sends the row to the next page. When a note goes on over the page or
// takes room from a row that can split, `NoteRoom.bottom` ends inside the row. The row is then
// placed again above that bottom, with the notes of its other lines gone (`mark`, `reset`).
// Which part of a row stays is decided by today's rules (`note-table-reference-band.ts`).

import type { NoteReference } from '../../boxes/block-box.ts';
import { referenceLineBottom, rowKeepsWithNext } from '../../note-table-reference-band.ts';
import { referenceRowCut } from '../../note-table-row-cut.ts';
import type {
  BlockFragmentRecord,
  TableCellFragmentRecord,
  TableRowFragmentRecord,
} from '../../semantic-records.ts';
import type { ReferencePlace } from './page-parts.ts';

export interface RowReference {
  readonly references: readonly NoteReference[];
  readonly place: ReferencePlace;
}

export interface PlacedRow {
  /** Repeated header rows move with the row, so they count in what the next page has to hold. */
  readonly blockTop: number;
  /** Content above the row stays on the page when the row leaves it. */
  readonly movable: boolean;
  /** The height of the page's text area. */
  readonly pageHeight: number;
  readonly compatibilityMode: number | undefined;
}

interface Cited {
  readonly paragraphId: string;
  readonly reference: NoteReference;
}

/** The references in blocks, in document order. A repeated header row refers to nothing here. */
function citedIn(blocks: readonly BlockFragmentRecord[]): readonly Cited[] {
  return blocks.flatMap((block): readonly Cited[] => {
    if (block.kind === 'table')
      return block.rows
        .filter(({ isHeaderRepeat }) => !isHeaderRepeat)
        .flatMap(({ cells }) => cells.flatMap((cell) => citedIn(cell.blocks)));
    return block.lines.flatMap(({ spans }, line) =>
      spans.flatMap(({ noteNav, range }) =>
        noteNav?.direction === 'to-note'
          ? [
              {
                paragraphId: range.paragraphId,
                reference: { note: noteNav.scopeId, offset: range.start, line },
              },
            ]
          : []
      )
    );
  });
}

export function noteReferencesOfRow(
  row: TableRowFragmentRecord,
  { blockTop, movable, pageHeight, compatibilityMode }: PlacedRow
): readonly RowReference[] {
  if (row.isHeaderRepeat) return [];
  const rowBottom = row.box.y + row.box.height;
  const bottomOf = (cell: TableCellFragmentRecord, { paragraphId, reference }: Cited): number => {
    const site = { paragraphId, atomOffset: reference.offset };
    const line = referenceLineBottom(cell, row, site, compatibilityMode);
    if (line === undefined || line === null) return rowBottom;
    // The rest of a row that is split already opens the next page, whatever its keeps say.
    if (row.hasContinuation) return line;
    return referenceRowCut(row, cell, line, compatibilityMode) ?? rowBottom;
  };
  // Header rows, the rest of a split row and rows that keep with the next one do not move alone.
  const isBound = row.isHeaderRow || row.isContinuation === true || rowKeepsWithNext(row);
  return row.cells.flatMap((cell) =>
    citedIn(cell.blocks).map((cited): RowReference => {
      const spans = row.isHeaderRow || (cell.rowSpan ?? 1) > 1;
      const bottom = spans ? rowBottom : bottomOf(cell, cited);
      return {
        references: [cited.reference],
        place: {
          top: row.box.y,
          bottom,
          fit: bottom,
          opening: bottom,
          blockTop,
          movable: movable && !isBound && !spans,
          isPair: false,
          isRow: true,
          ...(row.box.height > pageHeight + 0.001 ? { overflows: true as const } : {}),
        },
      };
    })
  );
}
