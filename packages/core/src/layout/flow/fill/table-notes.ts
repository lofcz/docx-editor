// The footnote references of a table row that a page just placed, and where their notes can start.
//
// A row takes part in the page as lines do: `NoteRoom.admit` is asked for each reference in
// order, and one 'move' sends the row to the next page. When a note goes on over the page or
// takes room from a row that can split, `NoteRoom.bottom` ends inside the row. The row is then
// placed again above that bottom, with the notes of its other lines gone (`mark`, `reset`).
// Which part of a row stays is decided by today's rules (`note-table-reference-band.ts`).

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { NOTE, paragraphContentFlags } from '../../../store/package/paragraph-content-flags.ts';
import type { NoteReference } from '../../boxes/block-box.ts';
import { withOwnMarks, type OwnMarkReferences } from '../../boxes/own-mark-references.ts';
import {
  referenceLine,
  referenceLineBottom,
  referencePairTop,
  rowKeepsWithNext,
} from '../../note-table-reference-band.ts';
import { noteInstance } from '../../note-projection.ts';
import { referenceRowCut, rowEndsAbove } from '../../note-table-row-cut.ts';
import type {
  BlockFragmentRecord,
  TableCellFragmentRecord,
  TableRowFragmentRecord,
} from '../../semantic-records.ts';
import { walkStoryParagraphs } from '../../story-paragraph-walk.ts';
import type { ReferencePlace } from './page-parts.ts';

export interface RowReference {
  readonly references: readonly NoteReference[];
  readonly place: ReferencePlace;
  /** Where the row can end higher, so that the line goes on with its note. */
  readonly endsAt?: number;
}

export interface PlacedRow {
  /** Repeated header rows move with the row, so they count in what the next page has to hold. */
  readonly blockTop: number;
  /** Absent where no note can move a line of the rows, as beside the text. */
  readonly rowsEnd?: {
    /** Where they have to end already. */
    readonly at: number;
    /** The height of the header rows that the next page repeats above the rest of a row. */
    readonly repeats: number;
  };
  /** Content above the row stays on the page when the row leaves it. */
  readonly movable: boolean;
  /** The row above keeps with this one, but not with its last lines. */
  readonly keepsStart?: boolean;
  /** The height of a row that is split here, with what the next page holds of it. */
  wholeHeight?(): number | undefined;
  /** The height of the page's text area. */
  readonly pageHeight: number;
  readonly compatibilityMode: number | undefined;
  /** The references of the table with a mark that the author wrote. */
  readonly ownMarks: OwnMarkReferences;
}

interface Cited {
  readonly paragraphId: string;
  readonly reference: NoteReference;
}

/** The references in blocks, in document order. A repeated header row refers to nothing here. */
function citedIn(
  blocks: readonly BlockFragmentRecord[],
  ownMarks: OwnMarkReferences
): readonly Cited[] {
  return blocks.flatMap((block): readonly Cited[] => {
    if (block.kind === 'table')
      return block.rows
        .filter(({ isHeaderRepeat }) => !isHeaderRepeat)
        .flatMap(({ cells }) => cells.flatMap((cell) => citedIn(cell.blocks, ownMarks)));
    const { paragraphId, lines, range } = block;
    const own = ownMarks
      .get(paragraphId)
      ?.filter(({ offset }) => offset >= range.start && offset < range.end);
    const written = withOwnMarks(
      [],
      own,
      lines.map((line) => line.range.start)
    ).map((reference) => ({ paragraphId, reference }));
    const cited = lines.flatMap(({ spans }, line) =>
      spans.flatMap(({ noteNav, range }) =>
        noteNav?.direction === 'to-note'
          ? [
              {
                paragraphId: range.paragraphId,
                reference: {
                  note: noteInstance(noteNav.scopeId, noteNav.reference),
                  offset: range.start,
                  line,
                },
              },
            ]
          : []
      )
    );
    if (written.length === 0) return cited;
    return [...cited, ...written].sort(
      (one, other) => one.reference.offset - other.reference.offset
    );
  });
}

const citing = new WeakMap<object, boolean>();
/** Whether a cell refers to a footnote or an endnote (CT_FtnEdnRef, ECMA-376 Part 1, 17.11.14). */
export function citesNotes(table: OoxmlElement): boolean {
  let known = citing.get(table);
  if (known === undefined) {
    known = false;
    for (const paragraph of walkStoryParagraphs([table]))
      if ((known = (paragraphContentFlags(paragraph) & NOTE) !== 0)) break;
    citing.set(table, known);
  }
  return known;
}

/** A row ends above a line when its room is this much less than the line needs. */
const LESS_THAN_LINE = 0.05;

export function noteReferencesOfRow(
  row: TableRowFragmentRecord,
  page: PlacedRow
): readonly RowReference[] {
  if (row.isHeaderRepeat) return [];
  const { blockTop, movable, keepsStart, wholeHeight, pageHeight, compatibilityMode } = page;
  const rowBottom = row.box.y + row.box.height;
  const bottomOf = (cell: TableCellFragmentRecord, { paragraphId, reference }: Cited): number => {
    const site = { paragraphId, atomOffset: reference.offset };
    const line = referenceLineBottom(cell, row, site, compatibilityMode);
    if (line === undefined || line === null) return rowBottom;
    // The rest of a row that is split already opens the next page, whatever its keeps say.
    if (row.hasContinuation) return line;
    return referenceRowCut(row, cell, line, compatibilityMode) ?? rowBottom;
  };
  const lineThatMoves = (cell: TableCellFragmentRecord, { paragraphId, reference }: Cited) => {
    const line = referenceLine(cell, { paragraphId, atomOffset: reference.offset });
    const isBelowEnd = !line || !page.rowsEnd || line.bottom - LESS_THAN_LINE >= page.rowsEnd.at;
    return !isBelowEnd && rowEndsAbove(row, cell, line.top, compatibilityMode) ? line : null;
  };
  // Header rows, the rest of a split row and rows that keep with the next one do not move alone.
  const isBound = row.isHeaderRow || row.isContinuation === true || rowKeepsWithNext(row);
  const whole = row.hasContinuation && !row.isContinuation ? wholeHeight?.() : undefined;
  return row.cells.flatMap((cell) =>
    citedIn(cell.blocks, page.ownMarks).map((cited): RowReference => {
      const spans = row.isHeaderRow || (cell.rowSpan ?? 1) > 1;
      const bottom = spans ? rowBottom : bottomOf(cell, cited);
      const { paragraphId, reference } = cited;
      const mayEnd = keepsStart && row.hasContinuation && !row.isContinuation && !row.placesWhole;
      const pair = mayEnd
        ? referencePairTop(row, { paragraphId, atomOffset: reference.offset })
        : null;
      const abovePair = pair !== null && pair > row.box.y + 0.001 ? pair : undefined;
      const line = abovePair === undefined && !spans ? lineThatMoves(cell, cited) : null;
      const endsAt = line ? line.bottom - LESS_THAN_LINE : abovePair;
      const above = line ? line.top - page.rowsEnd!.repeats : (abovePair ?? blockTop);
      return {
        ...(endsAt === undefined ? {} : { endsAt }),
        references: [cited.reference],
        place: {
          top: line?.top ?? abovePair ?? row.box.y,
          bottom,
          fit: bottom,
          opening: bottom,
          blockTop: above,
          movable: endsAt !== undefined || (movable && !isBound && !spans),
          isPair: false,
          isRow: true,
          ...(whole === undefined || endsAt !== undefined
            ? {}
            : { goesWith: row.box.y + whole - above }),
          ...(row.box.height > pageHeight + 0.001 ? { overflows: true as const } : {}),
        },
      };
    })
  );
}

/** The bottom rule that every cell of the row has (`w:bottom`, CT_Border, ECMA-376 Part 1, 17.4.3). */
const ruleBelow = (row: TableRowFragmentRecord): number =>
  Math.min(row.box.height, ...row.cells.map(({ borders }) => borders?.bottom?.widthPt ?? 0));

/**
 * The same for all rows of a table that stands beside the text (`w:tblpPr`, 17.4.57). Its anchor
 * decides where it stands, so no note can move one of its rows.
 */
export function noteReferencesBesideText(
  rows: readonly TableRowFragmentRecord[],
  page: Omit<PlacedRow, 'movable'>
): readonly RowReference[] {
  return rows.flatMap((row, index) => {
    const closes = index === rows.length - 1 && !row.hasContinuation;
    const own = { isAside: true as const, ...(closes ? { closingRule: ruleBelow(row) } : {}) };
    return noteReferencesOfRow(row, { ...page, movable: false }).map(({ references, place }) => ({
      references,
      place: { ...place, ...own },
    }));
  });
}
