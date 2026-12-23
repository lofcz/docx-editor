// One footnote or endnote as a box: a story of its own that pages take in pieces.
//
// A piece is named by places in the story, never by a page. The rest of a note after a place is
// cut from the whole note each time, so a page that starts inside a note gets the same rest
// whether the pages before it were just filled or are old.

import type { FlowPlace } from '../flow/flow-token.ts';
import { shiftFragments } from '../note-fragment-geometry.ts';
import type { NoteStoryLayout } from '../note-layout.ts';
import { splitNoteFragments, splitParagraphFragmentAt } from '../note-splitting.ts';
import { paragraphKeeps } from '../pagination-keeps.ts';
import type { BlockFragmentRecord } from '../semantic-records.ts';

/** A height that is not placed below another one, so the drift of a sum does not count. */
const SAME_HEIGHT = 0.001;

/** What one page takes of a note. */
export interface NotePiece {
  /** Null at the note's start. */
  readonly from: FlowPlace | null;
  /** The piece holds the end of the note. */
  readonly ends: boolean;
  /** Where the next page goes on; null at the note's start, and after its end. */
  readonly to: FlowPlace | null;
  readonly height: number;
  /** Lines of text, with one for a table; 0 when nothing fits. */
  readonly lines: number;
}

interface NoteRest {
  readonly fragments: readonly BlockFragmentRecord[];
  readonly height: number;
}

const blockOf = (fragment: BlockFragmentRecord): string =>
  fragment.kind === 'paragraph' ? fragment.paragraphId : fragment.id;

const placeOf = (fragment: BlockFragmentRecord): FlowPlace => ({
  block: blockOf(fragment),
  offset: fragment.kind === 'paragraph' ? fragment.range.start : 0,
});

const linesOf = (fragments: readonly BlockFragmentRecord[]): number =>
  fragments.reduce(
    (count, block) => count + (block.kind === 'paragraph' ? block.lines.length : 1),
    0
  );

export class NoteBox {
  constructor(
    private readonly laid: NoteStoryLayout,
    /** The note in the package. */
    readonly node: object
  ) {}

  get scope(): string {
    return this.laid.scopeId;
  }

  get height(): number {
    return this.laid.flowHeight;
  }

  /**
   * A line of the note can open it on the page of its reference. Notes with a table or with
   * paragraphs that keep with the next one (`w:keepNext`, ECMA-376 Part 1, 17.3.1.15) open
   * whole where they can.
   */
  get opensByLine(): boolean {
    return this.laid.fragments.every(
      (block) => block.kind === 'paragraph' && !paragraphKeeps(block.props).keepNext
    );
  }

  /** The bottom of the first line, or 0 when the note does not open with text. */
  get firstLine(): number {
    const [first] = this.laid.fragments;
    const line = first?.kind === 'paragraph' ? first.lines[0] : undefined;
    return line ? line.box.y + line.box.height : 0;
  }

  /** The blocks of the note, with their places in it. */
  get blocks(): readonly BlockFragmentRecord[] {
    return this.laid.fragments;
  }

  /** The height that is left from a place on. */
  heightFrom(from: FlowPlace | null): number {
    return this.rest(from).height;
  }

  /**
   * What fits in `room` from a place on. A paragraph keeps its widow lines together while a
   * page with `whole` room could give it more; a line taller than such a page is left out.
   */
  take(from: FlowPlace | null, room: number, whole: number): NotePiece {
    const { fragments, height } = this.rest(from);
    if (height <= room + SAME_HEIGHT)
      return { from, ends: true, to: null, height, lines: linesOf(fragments) };
    const { head, headHeight, tail } = splitNoteFragments(
      { ...this.laid, fragments, flowHeight: height },
      Math.max(0, room),
      { fullContentHeight: whole }
    );
    const [next] = tail;
    const goesOn = next && next !== this.laid.fragments[0];
    return {
      from,
      ends: !next,
      to: goesOn ? placeOf(next) : null,
      height: headHeight,
      lines: linesOf(head),
    };
  }

  /** The records of a piece, with the piece's top at 0. */
  fragments(from: FlowPlace | null, to: FlowPlace | null): NoteRest['fragments'] {
    const { fragments } = this.rest(from);
    if (!to) return fragments;
    const at = fragments.findIndex((fragment) => blockOf(fragment) === to.block);
    const last = fragments[at]!;
    const head = fragments.slice(0, at);
    const line = lineAt(last, to);
    if (line > 0 && last.kind === 'paragraph') head.push(splitParagraphFragmentAt(last, line).head);
    return head;
  }

  private rest(from: FlowPlace | null): NoteRest {
    const { fragments, flowHeight } = this.laid;
    if (!from) return { fragments, height: flowHeight };
    const at = fragments.findIndex((fragment) => blockOf(fragment) === from.block);
    if (at < 0) throw new Error(`${this.scope} has no block ${from.block}`);
    const first = fragments[at]!;
    const line = lineAt(first, from);
    const opens =
      line > 0 && first.kind === 'paragraph' ? splitParagraphFragmentAt(first, line).tail : first;
    const up = opens.box.y;
    return {
      fragments: shiftFragments([opens, ...fragments.slice(at + 1)], -up),
      // The story ends below the space after its last paragraph (17.3.1.33), also when an
      // earlier page holds its first lines.
      height: flowHeight - up,
    };
  }
}

/** The line of a paragraph that a place names; 0 for its start and for a table. */
function lineAt(fragment: BlockFragmentRecord, place: FlowPlace): number {
  if (fragment.kind !== 'paragraph' || place.offset === fragment.range.start) return 0;
  const line = fragment.lines.findIndex(({ range }) => range.start === place.offset);
  if (line < 0) throw new Error(`No line of ${place.block} starts at ${place.offset}`);
  return line;
}
