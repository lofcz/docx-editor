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

/** Where the rest `next` starts among `fragments`, which hold all of its block. */
function placeOf(
  next: BlockFragmentRecord,
  fragments: readonly BlockFragmentRecord[],
  from: FlowPlace | null
): FlowPlace {
  const block = blockOf(next);
  if (next.kind !== 'paragraph') return { block, offset: 0 };
  const offset = next.range.start;
  const whole = fragments.find((fragment) => blockOf(fragment) === block);
  const above = whole?.kind === 'paragraph' ? whole.lines.slice(0, -next.lines.length) : [];
  // The lines of a field's result all start at the field.
  const shown = above.filter(({ range }) => range.start === offset).length;
  const skipped =
    shown + (from?.block === block && from.offset === offset ? (from.skipped ?? 0) : 0);
  return { block, offset, ...(skipped > 0 ? { skipped } : {}) };
}

const linesOf = (fragments: readonly BlockFragmentRecord[]): number =>
  fragments.reduce(
    (count, block) => count + (block.kind === 'paragraph' ? block.lines.length : 1),
    0
  );

export class NoteBox {
  private readonly rests = new Map<string, NoteStoryLayout>();

  constructor(
    private readonly laid: NoteStoryLayout,
    /** Its name (`noteInstance`). */
    readonly scope: string,
    /** The note in the package. */
    readonly node: object,
    /** Lays out the note from a place on, where the lines of the whole note do not break. */
    private readonly layFrom: (from: FlowPlace) => NoteStoryLayout | null = () => null
  ) {}

  get height(): number {
    return this.laid.flowHeight;
  }

  /** The space before its first paragraph, which the one after the note above takes in. */
  get spaceBefore(): number {
    const [first] = this.laid.fragments;
    return first?.kind === 'paragraph' ? first.spacing.before : 0;
  }

  /** The space after its last paragraph. */
  get spaceAfter(): number {
    const last = this.laid.fragments[this.laid.fragments.length - 1];
    return last?.kind === 'paragraph' ? last.spacing.after : 0;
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
      to: goesOn ? placeOf(next, fragments, from) : null,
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
    const isRest = from?.block === to.block && from.offset === to.offset;
    const line = lineAt(last, isRest ? { ...to, skipped: skippedAfter(from, to) } : to);
    if (line === null) throw new Error(`No line of ${to.block} starts at ${to.offset}`);
    if (line > 0 && last.kind === 'paragraph') head.push(splitParagraphFragmentAt(last, line).head);
    return head;
  }

  private rest(from: FlowPlace | null): NoteRest {
    if (!from) return { fragments: this.laid.fragments, height: this.laid.flowHeight };
    const { fragments, flowHeight } = this.holding(from);
    const at = fragments.findIndex((fragment) => blockOf(fragment) === from.block);
    const first = fragments[at]!;
    const line = lineAt(first, from)!;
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

  /**
   * The note with a line that starts at `from`. A page of another width can hold the text above
   * a place inside a line. The rest breaks anew from there, as the text of the body does.
   */
  private holding(from: FlowPlace): NoteStoryLayout {
    const first = this.laid.fragments.find((fragment) => blockOf(fragment) === from.block);
    if (!first) throw new Error(`${this.scope} has no block ${from.block}`);
    if (lineAt(first, from) !== null) return this.laid;
    const name = `${from.block}\0${from.offset}`;
    let rest = this.rests.get(name);
    if (!rest) {
      const laid = this.layFrom(from);
      if (!laid?.fragments.length)
        throw new Error(`${this.scope} has no text at ${from.offset} of ${from.block}`);
      this.rests.set(name, (rest = laid));
    }
    return rest;
  }
}

/** How many of the lines that start at one offset stand between two places. */
const skippedAfter = (from: FlowPlace, to: FlowPlace): number =>
  (to.skipped ?? 0) - (from.skipped ?? 0);

/**
 * The line of a paragraph that a place names; 0 for its start and for a table. Null where no line
 * starts at the place.
 */
function lineAt(fragment: BlockFragmentRecord, { offset, skipped = 0 }: FlowPlace): number | null {
  if (fragment.kind !== 'paragraph') return 0;
  if (offset === fragment.range.start && skipped === 0) return 0;
  const line = fragment.lines.findIndex(({ range }) => range.start === offset);
  return line < 0 ? null : Math.min(line + skipped, fragment.lines.length - 1);
}
