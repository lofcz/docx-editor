// Where a table row ends for the note that one of its lines cites.
//
// Notes start below the line itself only when the row can go on over the page below that line
// (`note-table-row-cut.ts`). A row that the page has already split takes the line as it is. Every
// other row counts with its whole box, which includes the cells' space after, their bottom
// margins and a minimum height.

import { isOutOfFlowFragment } from './fragment-flow.ts';
import { fragmentOwnsPosition, lineSegments, segmentOwnsAtomOffset } from './line-segments.ts';
import { paragraphKeeps } from './pagination-keeps.ts';
import { referenceRowCut } from './note-table-row-cut.ts';
import type {
  BlockFragmentRecord,
  TableCellFragmentRecord,
  TableRowFragmentRecord,
} from './semantic-records.ts';

interface NoteRefSite {
  readonly paragraphId: string;
  readonly atomOffset: number;
}

function blocksOwn(blocks: readonly BlockFragmentRecord[], ref: NoteRefSite): boolean {
  for (const block of blocks) {
    if (block.kind === 'paragraph') {
      if (fragmentOwnsPosition(block, ref.paragraphId, ref.atomOffset)) return true;
      continue;
    }
    for (const row of block.rows) {
      if (row.isHeaderRepeat) continue;
      for (const cell of row.cells) {
        if (blocksOwn(cell.blocks, ref)) return true;
      }
    }
  }
  return false;
}

/**
 * The row keeps with the next one (`table-row-keeps.ts`) when the first paragraph of its
 * first cell resolves `w:keepNext`. Fragment props are the paragraph's resolved properties,
 * so a keep from a paragraph style counts here as a direct one does. Any cell counts, which
 * errs toward the table band.
 */
export function rowKeepsWithNext(row: TableRowFragmentRecord): boolean {
  for (const cell of row.cells) {
    const first = cell.blocks[0];
    if (first?.kind === 'paragraph' && paragraphKeeps(first.props).keepNext) return true;
  }
  return false;
}

/** The line of a paragraph of `cell` that cites the note, or null inside a nested table. */
export function referenceLine(
  cell: TableCellFragmentRecord,
  ref: NoteRefSite
): { readonly top: number; readonly bottom: number } | null {
  for (const block of cell.blocks) {
    if (block.kind !== 'paragraph' || !fragmentOwnsPosition(block, ref.paragraphId, ref.atomOffset))
      continue;
    const line = block.lines.find((candidate) =>
      lineSegments(candidate).some((segment) =>
        segmentOwnsAtomOffset(segment, ref.paragraphId, ref.atomOffset)
      )
    );
    return line ? { top: line.box.y, bottom: line.box.y + line.box.height } : null;
  }
  return null;
}

/**
 * The first provable boundary below the reference in page coordinates. Return
 * undefined for a row-only bound and null for a clipped reference line.
 */
export function referenceLineBottom(
  cell: TableCellFragmentRecord,
  row: TableRowFragmentRecord,
  ref: NoteRefSite,
  compatibilityMode?: number
): number | null | undefined {
  if (cell.textDirection) return undefined;
  for (const block of cell.blocks) {
    if (block.kind === 'table') {
      // A w:tc (CT_Tc, ECMA-376 Part 1, 17.4.65) can contain a w:tbl
      // (CT_Tbl, 17.4.37). In a continuing row, reserve below the whole
      // nested table only if every cell can break there or farther down.
      if (!row.hasContinuation || !blocksOwn([block], ref)) continue;
      const end = block.box.y + block.box.height;
      if (
        block.positioned ||
        block.floatingWrap ||
        isOutOfFlowFragment(block) ||
        block.box.y < row.box.y - 0.001 ||
        end > row.box.y + row.box.height + 0.001
      )
        return undefined;
      return referenceRowCut(row, cell, end, compatibilityMode) ?? undefined;
    }
    if (!fragmentOwnsPosition(block, ref.paragraphId, ref.atomOffset)) continue;
    for (const line of block.lines) {
      for (const segment of lineSegments(line)) {
        if (!segmentOwnsAtomOffset(segment, ref.paragraphId, ref.atomOffset)) continue;
        const bottom = line.box.y + line.box.height;
        const inside =
          line.box.y >= row.box.y - 0.001 && bottom <= row.box.y + row.box.height + 0.001;
        return inside ? bottom : null;
      }
    }
    return null;
  }
  return undefined;
}

/**
 * A w:keepNext (CT_OnOff, ECMA-376 Part 1, 17.3.1.15) can bind a heading
 * to the start of a w:tr (CT_Row, 17.4.78) without binding its last lines.
 * In a single cell, keep a blank w:p (CT_P, 17.3.1.22) with the lone
 * opening line of a split paragraph carrying w:footnoteReference
 * (CT_FtnEdnRef, 17.11.14). The top of that pair, or null for another row.
 */
export function referencePairTop(row: TableRowFragmentRecord, ref: NoteRefSite): number | null {
  const cell = row.cells[0];
  if (
    !cell ||
    row.cells.length !== 1 ||
    cell.textDirection ||
    cell.vMergeContinue ||
    (cell.rowSpan ?? 1) > 1
  )
    return null;
  const blocks = cell.blocks;
  const blankIndex = blocks.length - 2;
  const blank = blocks[blankIndex];
  const text = blocks[blankIndex + 1];
  if (blank?.kind !== 'paragraph' || text?.kind !== 'paragraph') return null;
  const line = blank.lines[0];
  if (
    !line ||
    blank.lines.length !== 1 ||
    blank.fragmentIndex !== 0 ||
    !blank.paragraphEnd ||
    blank.marker ||
    line.spans.length ||
    line.drawings?.length ||
    line.range.start !== line.range.end ||
    blank.positionedFrame ||
    isOutOfFlowFragment(blank) ||
    blank.box.height <= 0 ||
    text.fragmentIndex !== 0 ||
    text.positionedFrame ||
    isOutOfFlowFragment(text)
  )
    return null;
  const before = blocks[blankIndex - 1];
  if (!before || (before.kind === 'paragraph' && paragraphKeeps(before.props).keepNext))
    return null;
  if (text.paragraphEnd || text.lines.length !== 1) return null;
  return lineSegments(text.lines[0]!).some((segment) =>
    segmentOwnsAtomOffset(segment, ref.paragraphId, ref.atomOffset)
  )
    ? blank.box.y
    : null;
}
