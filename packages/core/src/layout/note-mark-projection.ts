// The numbers of notes on laid out text: in the citations of the body and in front of each note.
//
// A number that restarts on every page is known only with its page. The text was measured with
// the widest number that can stand there, so another number changes no line.

import type {
  BlockFragmentRecord,
  LineRecord,
  ParagraphFragmentRecord,
  StyleSpanRecord,
} from './semantic-records.ts';

/** Marks by note scope (`footnote:3`). Null: the reference has a mark of its own. */
export type NoteMarks = ReadonlyMap<string, string | null>;

/** `blocks` with these marks. What does not change stays the same object. */
export function blocksWithNoteMarks(
  blocks: readonly BlockFragmentRecord[],
  marks: NoteMarks
): readonly BlockFragmentRecord[] {
  let changed = false;
  const next = blocks.map((block) => {
    if (block.kind === 'paragraph') {
      const updated = paragraphWithNoteMarks(block, marks);
      if (updated !== block) changed = true;
      return updated;
    }
    let rowsChanged = false;
    const rows = block.rows.map((row) => {
      let cellsChanged = false;
      const cells = row.cells.map((cell) => {
        const nested = blocksWithNoteMarks(cell.blocks, marks);
        if (nested === cell.blocks) return cell;
        cellsChanged = true;
        return { ...cell, blocks: nested };
      });
      if (!cellsChanged) return row;
      rowsChanged = true;
      return { ...row, cells };
    });
    if (!rowsChanged) return block;
    changed = true;
    return { ...block, rows };
  });
  return changed ? next : blocks;
}

function paragraphWithNoteMarks(
  fragment: ParagraphFragmentRecord,
  marks: NoteMarks
): ParagraphFragmentRecord {
  let linesChanged = false;
  const lines = fragment.lines.map((line) => {
    const updated = lineWithNoteMarks(line, marks);
    if (updated !== line) linesChanged = true;
    return updated;
  });
  return linesChanged ? { ...fragment, lines } : fragment;
}

function lineWithNoteMarks(line: LineRecord, marks: NoteMarks): LineRecord {
  let spansChanged = false;
  const spans = line.spans.map((span) => {
    const updated = spanWithNoteMark(span, marks);
    if (updated !== span) spansChanged = true;
    return updated;
  });
  return spansChanged ? { ...line, spans } : line;
}

function spanWithNoteMark(span: StyleSpanRecord, marks: NoteMarks): StyleSpanRecord {
  if (!span.projected || !span.noteNav) return span;
  const mark = marks.get(span.noteNav.scopeId);
  // Absent key: leave provisional text (dangling / unknown). null = customMarkFollows.
  if (mark === undefined) return span;
  const text = mark ?? '';
  if (span.text === text) return span;
  // Keep box.width — eachPage reserved measurement already sized for the widest mark.
  return { ...span, text };
}
