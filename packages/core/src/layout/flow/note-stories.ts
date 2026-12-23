// The note stories of one document version, laid out at the widths that its pages ask for.

import {
  formatNoteScopeId,
  noteIdOf,
  parseNoteScopeId,
  type NoteKind,
} from '../../store/package/note-nodes.ts';
import { NoteBox } from '../boxes/note-boxes.ts';
import { footnoteContinuationNotice } from '../note-continuation-notice.ts';
import {
  findSpecialNote,
  layoutNoteById,
  layoutNoteCached,
  layoutNoteSeparator,
  normalNotesOf,
  noteSeparatorAreaBox,
  type LayoutNoteStoryOptions,
  type NoteSeparatorLayout,
  type NoteStoryLayout,
  type NoteStoryLayoutCache,
} from '../note-layout.ts';
import type { NotesLayoutInput } from '../note-layout-input.ts';
import { instanceParts, type NoteMarkContext } from '../note-projection.ts';
import { noteStoryOptions } from '../note-story-options.ts';
import type { NoteAreaRecord } from '../semantic-records.ts';
import type { FlowPlace } from './flow-token.ts';
import { sameNotesInput } from './same-notes.ts';

/** The text area of a page, as its notes see it. */
export interface NotesPage {
  readonly height: number;
  readonly width: number;
  /** The section of the page: its line grid, and where its notes stand. */
  readonly section: number;
  readonly oneColumn: boolean;
}

export type SeparatorKind = 'separator' | 'continuationSeparator';

const SHARED = ['separator', 'continuationSeparator', 'continuationNotice'] as const;
const sameList = <T>(left: readonly T[], right: readonly T[]): boolean =>
  left.length === right.length && left.every((one, at) => one === right[at]);

export class NoteStories {
  private readonly stories: NoteStoryLayoutCache = new Map();
  private readonly boxes = new WeakMap<NoteStoryLayout, NoteBox>();
  private readonly separators = new Map<string, NoteSeparatorLayout>();
  private readonly nodes = new Map<string, object>();

  /** The separators and the notice, which stand with the notes of any page (17.11.1, 17.11.23). */
  private readonly shared: readonly (object | undefined)[];

  constructor(
    readonly input: NotesLayoutInput,
    readonly marks: NoteMarkContext
  ) {
    this.shared = [input.footnotesPart, input.endnotesPart].flatMap((part) =>
      SHARED.map((type) => findSpecialNote(part, type))
    );
    for (const kind of ['footnote', 'endnote'] as const)
      for (const node of normalNotesOf(this.partOf(kind)))
        this.nodes.set(formatNoteScopeId(kind, noteIdOf(node)!), node);
  }

  /**
   * The scopes of the notes whose text is another one than in `before`, or all where the pages hold
   * another separator or notice with them, or where a setting of the notes is another one.
   */
  changedSince(before: NoteStories): ReadonlySet<string> {
    const scopes = new Set([...this.nodes.keys(), ...before.nodes.keys()]);
    const { footnotesPart, endnotesPart } = before.input;
    const settings = { ...this.input, footnotesPart, endnotesPart };
    if (!sameList(this.shared, before.shared) || !sameNotesInput(before.input, settings))
      return scopes;
    return new Set(
      [...scopes].filter((scope) => this.nodes.get(scope) !== before.nodes.get(scope))
    );
  }

  markOf(name: string): string | null {
    const { scopeId, reference } = instanceParts(name);
    const { marks, repeats } = this.marks;
    return (reference === undefined ? marks.get(scopeId) : repeats?.get(reference)) ?? null;
  }

  /** Null for a note that the document does not hold. */
  boxOf(name: string, page: Pick<NotesPage, 'width' | 'section'>): NoteBox | null {
    const { scopeId, reference } = instanceParts(name);
    const node = this.nodes.get(scopeId);
    const note = parseNoteScopeId(scopeId);
    if (!node || !note) return null;
    const part = this.partOf(note.noteKind);
    const options = {
      ...this.options(page.section),
      ...(reference === undefined ? {} : { copy: { reference, mark: this.markOf(name) } }),
    };
    const laid = layoutNoteCached(part, note.noteId, page.width, options, this.stories);
    if (!laid) return null;
    let box = this.boxes.get(laid);
    if (!box) {
      const layFrom = (from: FlowPlace) =>
        layoutNoteById(part, note.noteId, page.width, { ...options, from });
      this.boxes.set(laid, (box = new NoteBox(laid, name, node, layFrom)));
    }
    return box;
  }

  notice({ width, height, section }: NotesPage): NoteStoryLayout | undefined {
    const options = this.options(section);
    return footnoteContinuationNotice(this.input, width, height, options, this.stories);
  }

  /** The document has a continuation notice that no page of this size can show. */
  noticeIsTooTall({ width, height, section }: NotesPage): boolean {
    const reasons: string[] = [];
    footnoteContinuationNotice(
      this.input,
      width,
      height,
      this.options(section),
      this.stories,
      reasons
    );
    return reasons.length > 0;
  }

  separator(
    kind: SeparatorKind,
    noteKind: NoteKind,
    { width, height, section }: Pick<NotesPage, 'width' | 'height' | 'section'>
  ): NoteSeparatorLayout {
    const key = `${kind}\0${noteKind}\0${width}\0${height}`;
    let laid = this.separators.get(key);
    if (!laid) {
      const { footnotesPart, endnotesPart } = this.input;
      // Footnotes at the end of a section or document stand under the endnote separator.
      const part = noteKind === 'footnote' ? footnotesPart : (endnotesPart ?? footnotesPart);
      const options = this.options(section);
      laid = layoutNoteSeparator(part, kind, width, options, noteKind, height);
      this.separators.set(key, laid);
    }
    return laid;
  }

  private partOf(kind: NoteKind) {
    return kind === 'footnote' ? this.input.footnotesPart : this.input.endnotesPart;
  }

  private options(section: number): LayoutNoteStoryOptions {
    return noteStoryOptions(this.input, this.marks, section);
  }
}

/** The record of a separator that stands at `(x, y)`. */
export function separatorRecord(
  laid: NoteSeparatorLayout,
  x: number,
  y: number,
  width: number
): NonNullable<NoteAreaRecord['separator']> {
  const { kind, fragments, synthetic, ruleStyle, ruleColor } = laid;
  return {
    kind,
    box: noteSeparatorAreaBox(laid, x, width, y),
    fragments,
    synthetic,
    ...(ruleStyle === undefined ? {} : { ruleStyle }),
    ...(ruleColor === undefined ? {} : { ruleColor }),
  };
}
