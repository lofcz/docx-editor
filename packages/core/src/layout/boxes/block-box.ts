// The laid-out form of one block, apart from any page.
//
// A box follows from the block's content, the width and the facts that it read. It does not
// know its page or its place there. It has two halves:
//
// - the PROFILE: all that pagination asks. Small, kept for every block that was laid out.
// - the CONTENT: lines, spans and cells for paint, caret and hit tests. Large, kept for blocks
//   near the view and made again on demand.
//
// An edit that leaves the profile as it was moves nothing. No page is filled again: the pages
// keep the box, and paint gets one changed box. That is the path of a plain key, and it is
// not a special case.

import type { PersistentSequence } from '../../store/story-index/persistent-sequence.ts';
import type { ParagraphFragmentRecord, TableFragmentRecord } from '../semantic-records.ts';

/** A fact from outside the block, with the value that the box used. */
export type BoxRead =
  /** The marker's text decides paint only, as long as it fits the room before the text. */
  | { readonly kind: 'list-marker'; readonly text: string; readonly roomPt: number }
  | { readonly kind: 'note-mark'; readonly note: string; readonly widthPt: number }
  | { readonly kind: 'reference'; readonly field: string; readonly value: string }
  | { readonly kind: 'drawing'; readonly resource: string; readonly epoch: number }
  | { readonly kind: 'neighbour'; readonly side: 'before' | 'after'; readonly key: string };

/** One box input. Equal inputs give the same box. */
export interface BoxInput {
  readonly block: string;
  /** The immutable content node. Identity is equality. */
  readonly content: object;
  readonly widthPt: number;
  /** Styles, fonts, compatibility rules, markup view, host appearance: one comparable epoch. */
  readonly environment: string;
}

/** What pagination asks of a run of lines. Positions are model offsets. */
export interface LineProfile {
  /** The first model offset of each line, then the end of the last. */
  readonly offsets: Int32Array;
  readonly heights: Float64Array;
  /** Bits of {@link LINE_BREAK_AFTER}; zero for almost every line. */
  readonly flags: Uint8Array;
}
export const LINE_BREAK_AFTER = Object.freeze({ page: 1, column: 2 });

export interface BlockRules {
  readonly spaceBefore: number;
  readonly spaceAfter: number;
  readonly keepNext: boolean;
  readonly keepLines: boolean;
  readonly widowControl: boolean;
  readonly breakBefore: boolean;
  /** Borders and fill join the neighbours with the same key. */
  readonly groupKey: string;
}

export interface NoteReference {
  readonly note: string;
  readonly offset: number;
}

export interface ParagraphProfile {
  readonly kind: 'paragraph';
  readonly lines: LineProfile;
  readonly rules: BlockRules;
  readonly notes: readonly NoteReference[];
  /** Floats anchored here. A page with one runs its wrap search; others never do. */
  readonly anchors: readonly string[];
}

export interface RowProfile {
  readonly row: string;
  readonly height: number;
  readonly repeatsAsHeader: boolean;
  readonly cantSplit: boolean;
  readonly keepNext: boolean;
  /** The row takes part in a vertical merge, so it breaks only with its band. */
  readonly mergeBand: string | null;
  readonly notes: readonly NoteReference[];
  readonly anchors: readonly string[];
  /** Least and preferred width for each grid column that the row's cells set alone. */
  readonly columnWidths: readonly { readonly least: number; readonly preferred: number }[];
}

/** Sums over rows. Column widths join by maximum, so an autofit table asks only the root. */
export interface RowSums {
  readonly height: number;
  readonly notes: number;
  readonly anchors: number;
  readonly columnWidths: RowProfile['columnWidths'];
}

/**
 * A table is a sequence of rows. An edit in a cell makes that cell's boxes and that row again.
 * Other rows are read only when a grid column gets another width.
 */
export interface TableProfile {
  readonly kind: 'table';
  readonly rows: PersistentSequence<RowProfile, RowSums>;
  readonly grid: readonly number[];
  readonly rules: BlockRules;
}

export type BlockProfile = ParagraphProfile | TableProfile;

export interface BlockBox {
  readonly input: BoxInput;
  readonly profile: BlockProfile;
  readonly reads: readonly BoxRead[];
}

/** The records of today, for the part of a block that one page shows. Built on demand. */
export interface BoxContent {
  readonly box: BlockBox;
  fragment(from: number, to: number): ParagraphFragmentRecord | TableFragmentRecord;
}

export interface BoxStore {
  /** The box of a block at a width. Reuses the last one when input and reads are the same. */
  boxOf(input: BoxInput): BlockBox;
  contentOf(box: BlockBox): BoxContent;
  /** Drop contents far from the view. Profiles stay. */
  releaseContents(keep: (block: string) => boolean): void;
  readonly bytes: { readonly profiles: number; readonly contents: number };
}
