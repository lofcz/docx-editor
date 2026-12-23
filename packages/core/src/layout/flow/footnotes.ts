// The footnotes of a document for its pages: what each page measures them with, and the records
// that the page shows.

import { parseNoteScopeId } from '../../store/package/note-nodes.ts';
import type { NoteReference } from '../boxes/block-box.ts';
import { hasCompatibilityRule } from '../compatibility/compatibility-rules.ts';
import { noteAreaKeepsNoticeRoom, placeContinuationNotice } from '../note-continuation-notice.ts';
import { noteSeparatorClearancePt } from '../note-layout.ts';
import { blocksWithNoteMarks, marksIn, type NoteMarks } from '../note-mark-projection.ts';
import { instanceParts } from '../note-projection.ts';
import type { LayoutBox, NoteAreaRecord } from '../semantic-records.ts';
import type { EndNoteRun } from './end-notes.ts';
import type { PlacedNotes } from './page-filler.ts';
import type { PageNotes } from './fill/note-room.ts';
import { separatorRecord, type NotesPage, type NoteStories } from './note-stories.ts';

const noteOf = (name: string) => {
  const { scopeId } = instanceParts(name);
  return { noteKind: 'footnote' as const, noteId: parseNoteScopeId(scopeId)!.noteId, scopeId };
};

export class Footnotes {
  private readonly elsewhere: ReadonlySet<string>;

  /** Notes of `runs` stand at the end of a section or of the document, and not on the page. */
  constructor(
    private readonly stories: NoteStories,
    runs: readonly EndNoteRun[] = []
  ) {
    this.elsewhere = new Set(runs.flatMap(({ notes }) => notes));
  }

  on(page: NotesPage): PageNotes {
    const { stories } = this;
    const { compatibilityMode } = stories.input;
    const { elsewhere } = this;
    const isBeneath = this.positionIn(page.section) === 'beneathText';
    const heightOf = (kind: PlacedNotes['separator']) =>
      stories.separator(kind, 'footnote', page).flowHeight;
    const spaceAfterOf = (kind: PlacedNotes['separator']) =>
      stories.separator(kind, 'footnote', page).spaceAfter ?? 0;
    return {
      height: page.height,
      oneColumn: page.oneColumn,
      beneathText: isBeneath,
      separators: {
        separator: heightOf('separator'),
        continuationSeparator: heightOf('continuationSeparator'),
      },
      separatorSpaceAfter: {
        separator: spaceAfterOf('separator'),
        continuationSeparator: spaceAfterOf('continuationSeparator'),
      },
      spacesAddUp: stories.input.styleCascade?.fixedParagraphSpacing === true,
      separatorBelowTable: (kind, closingRule) => {
        const separator = stories.separator(kind, 'footnote', page);
        const rule = isBeneath ? undefined : closingRule;
        return noteSeparatorClearancePt(separator, rule, compatibilityMode);
      },
      carriedSeparator: hasCompatibilityRule(compatibilityMode, 'noteContinuationKeepsSeparator')
        ? 'separator'
        : 'continuationSeparator',
      notice: stories.notice(page)?.flowHeight ?? 0,
      keepsNoticeRoom: noteAreaKeepsNoticeRoom(compatibilityMode),
      tallRowsStay: hasCompatibilityRule(compatibilityMode, 'tallRowStaysWhole'),
      footnote: ({ note }: NoteReference) =>
        elsewhere.has(note) || !note.startsWith('footnote:') ? null : stories.boxOf(note, page),
      carried({ scope }) {
        const box = stories.boxOf(scope, page);
        if (!box) throw new Error(`No note ${scope}`);
        return box;
      },
    };
  }

  /**
   * The records of a page's notes. `contentBox` is the text area on the sheet, and `marks` the
   * numbers that restart on this page (`page-note-marks.ts`).
   */
  record(
    { separator, top, height, notice, pieces }: PlacedNotes,
    page: NotesPage,
    contentBox: LayoutBox,
    marks: NoteMarks = new Map()
  ): NoteAreaRecord {
    const { stories } = this;
    const { x, y, width } = contentBox;
    const last = pieces[pieces.length - 1]!;
    const laid = stories.separator(separator, 'footnote', page);
    const end = last.y + last.height;
    // A page without room for the notice of a note that goes on leaves it out, and says so.
    const own = notice ? stories.notice(page) : undefined;
    const isShown = own !== undefined && end + own.flowHeight <= top + height + 0.001;
    const isRefused = notice && !isShown && (own !== undefined || stories.noticeIsTooTall(page));
    return {
      kind: 'footnotes',
      placement: this.positionIn(page.section) === 'beneathText' ? 'beneathText' : 'pageBottom',
      box: { x, y: y + top, width, height },
      separator: separatorRecord(laid, x, y + top, width),
      notes: pieces.map((piece) => ({
        ...noteOf(piece.scope),
        mark: piece.opened ? null : (marks.get(piece.scope) ?? stories.markOf(piece.scope)),
        ...(piece.opened ? { continuation: true as const } : {}),
        box: { x, y: y + piece.y, width, height: piece.height },
        fragments: blocksWithNoteMarks(
          stories.boxOf(piece.scope, page)!.fragments(piece.from, piece.to),
          marksIn(piece.scope, marks)
        ),
      })),
      ...placeContinuationNotice(isShown ? own : undefined, x, y + end, width),
      ...(isRefused ? { fallbackReason: 'note-continuation-notice-height-cap' } : {}),
    };
  }

  private positionIn(section: number): string {
    const { footnotePropsBySection: all, documentFootnoteProps } = this.stories.input;
    return (all[section] ?? all[0] ?? documentFootnoteProps).pos;
  }
}
