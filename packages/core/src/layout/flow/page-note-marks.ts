// Note numbers that restart on every page (`w:numRestart` eachPage, ECMA-376 Part 1, 17.11.19).
//
// They follow from the citations that a page shows, so they are read when its records are made.
// No page depends on them: lines are measured with the widest number that can stand there.

import { noteReferenceSections, type PageRefHit } from '../note-ref-hit.ts';
import type { NoteKind } from '../../store/package/note-nodes.ts';
import { parseNoteScopeId } from '../../store/package/note-nodes.ts';
import type { NotesLayoutInput } from '../note-layout-input.ts';
import type { NoteMarks } from '../note-mark-projection.ts';
import { footnotePropsFor } from '../note-marks.ts';
import { deriveNoteDisplayMarksResolved, type NoteReferenceSite } from '../note-numbering.ts';
import { instanceParts, noteInstance } from '../note-projection.ts';
import { endnotePropsFor } from '../section-endnotes.ts';
import type { BlockFragmentRecord } from '../semantic-records.ts';

export class PageNoteMarks {
  private constructor(
    private readonly input: NotesLayoutInput,
    private readonly sections: ReadonlyMap<string, number>
  ) {}

  /** Null when no section restarts its numbers on every page. */
  static of(hits: readonly PageRefHit[], input: NotesLayoutInput): PageNoteMarks | null {
    const marks = new PageNoteMarks(input, noteReferenceSections(hits));
    const restarts = hits.some(({ noteKind, sectionIndex }) =>
      marks.restartsOnPage(noteKind, sectionIndex)
    );
    return restarts ? marks : null;
  }

  /**
   * The marks that one page shows. The citations in its body decide them. A repeated header row
   * and a note that waited for this page keep the number that an earlier page gave (`known`).
   */
  on(
    fragments: readonly BlockFragmentRecord[],
    notes: readonly string[],
    known: NoteMarks
  ): NoteMarks {
    const sites: Record<NoteKind, (NoteReferenceSite & { readonly name: string })[]> = {
      footnote: [],
      endnote: [],
    };
    for (const name of citedIn(ownRows(fragments))) {
      const { scopeId } = instanceParts(name);
      const note = parseNoteScopeId(scopeId);
      const sectionIndex = this.sections.get(scopeId);
      if (note && sectionIndex !== undefined)
        sites[note.noteKind].push({ noteId: note.noteId, sectionIndex, pageIndex: 0, name });
    }
    const marks = new Map<string, string | null>();
    for (const scope of [...citedIn(repeatedRows(fragments)), ...notes]) {
      const mark = known.get(scope);
      if (mark !== undefined) marks.set(scope, mark);
    }
    for (const kind of ['footnote', 'endnote'] as const) {
      const derived = deriveNoteDisplayMarksResolved(kind, sites[kind], (section) =>
        this.propertiesOf(kind, section)
      );
      for (const [at, { mark }] of derived.entries()) {
        const { sectionIndex, name } = sites[kind][at]!;
        if (this.restartsOnPage(kind, sectionIndex)) marks.set(name, mark);
      }
    }
    return marks;
  }

  private restartsOnPage(kind: NoteKind, section: number): boolean {
    return this.propertiesOf(kind, section).numRestart === 'eachPage';
  }

  private propertiesOf(kind: NoteKind, section: number) {
    return kind === 'footnote'
      ? footnotePropsFor(this.input, section)
      : endnotePropsFor(this.input, section);
  }
}

type Blocks = readonly BlockFragmentRecord[];

/** The blocks of a page without the header rows that a table repeats, and those rows alone. */
const ownRows = (blocks: Blocks): Blocks => withRows(blocks, false);
const repeatedRows = (blocks: Blocks): Blocks =>
  withRows(
    blocks.filter(({ kind }) => kind === 'table'),
    true
  );
const withRows = (blocks: Blocks, repeated: boolean): Blocks =>
  blocks.map((block) =>
    block.kind === 'table'
      ? { ...block, rows: block.rows.filter((row) => row.isHeaderRepeat === repeated) }
      : block
  );

/** The notes that text refers to with a number, in order. */
function citedIn(blocks: Blocks): readonly string[] {
  return blocks.flatMap((block): readonly string[] => {
    if (block.kind === 'table')
      return block.rows.flatMap(({ cells }) => cells.flatMap((cell) => citedIn(cell.blocks)));
    return block.lines.flatMap(({ spans }) =>
      spans.flatMap(({ noteNav }) =>
        noteNav?.direction === 'to-note' ? [noteInstance(noteNav.scopeId, noteNav.reference)] : []
      )
    );
  });
}
