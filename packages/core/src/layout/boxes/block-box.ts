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
import type { FlowPlace } from '../flow/flow-token.ts';
import type { ParagraphFragmentRecord, TableFragmentRecord } from '../semantic-records.ts';

/** A fact from outside the block, with the value that the box used. */
export type BoxRead =
  /** The marker's text decides paint only, as long as it fits the room before the text. */
  | { readonly kind: 'list-marker'; readonly text: string; readonly roomPt: number }
  | { readonly kind: 'note-mark'; readonly note: string; readonly widthPt: number }
  | { readonly kind: 'reference'; readonly field: string; readonly value: string }
  | { readonly kind: 'drawing'; readonly resource: string; readonly epoch: number };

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
  /**
   * The part of each height that may hang below the page's text area when the line is the last
   * one there (`trailingSpacing`). Null when no line has any.
   */
  readonly hangs: Float64Array | null;
  /**
   * What each line loses when it opens a page (`suppress-top-spacing.ts`). It depends on the
   * line's baseline, so it is a value per line. Null when no line loses any.
   */
  readonly topTrims: Float64Array | null;
  /** Bits of {@link LINE_FLAGS}; zero for almost every line. */
  readonly flags: Uint8Array;
}
export const LINE_FLAGS = Object.freeze({
  pageBreakAfter: 1,
  columnBreakAfter: 2,
  /** The line holds nothing but the break that ends it: text after it still opens the page. */
  onlyBreak: 4,
  /** The line holds no text, no picture and no break, as the last line after a break can. */
  empty: 8,
});

/**
 * What a block tells its neighbours about the space between them, and what it asks of theirs:
 * contextual spacing and the automatic spaces inside a list. `spaceBeside` puts the facts of
 * three blocks together, and a box never reads the block beside it. A paragraph that a hidden
 * mark took out is no block: the kept paragraph beside it stands in the flow as a copy that
 * names it (`hidden-paragraph-mark.ts`), so it belongs to the content of the box.
 */
export interface SpacingFacts {
  /** `w:contextualSpacing` (CT_OnOff, ECMA-376 Part 1, 17.3.1.9). */
  readonly contextual: boolean;
  /** The paragraph's own style; null for the implicit one. */
  readonly style: string | null;
  /**
   * The styles that the block above and the block below compare with. A table opens with its
   * first paragraph and closes with the mark of its last row. Undefined matches nothing.
   */
  readonly opensWith: string | null | undefined;
  readonly closesWith: string | null | undefined;
  /**
   * The style of a paragraph beside this one that a hidden mark took out of the flow. It is
   * the neighbour on its side, in place of the block that stands there.
   */
  readonly removedAbove?: string | null;
  readonly removedBelow?: string | null;
  /** The list that the paragraph counts in, and whether its end still belongs to that list. */
  readonly list: string | null;
  readonly endsInList: boolean;
  /** The block's own spaces beside a block of the same list or style. */
  readonly inList: { readonly before: number; readonly after: number };
  /** The space before is automatic (`w:beforeAutospacing`, 17.3.1.33). */
  readonly automaticBefore: boolean;
  /** A table that stands beside the text. */
  readonly floats: boolean;
}

export interface BlockRules {
  /** The block's own spaces. `spaceBeside` gives those between two blocks. */
  readonly spaceBefore: number;
  readonly spaceAfter: number;
  readonly spacing: SpacingFacts;
  readonly keepNext: boolean;
  readonly keepLines: boolean;
  readonly widowControl: boolean;
  /**
   * The paragraph's own `w:pageBreakBefore`. A filler ignores it for an empty mark that ends a
   * section with other blocks: see `closesSection`.
   */
  readonly breakBefore: boolean;
  /** What a paragraph that ends its section holds (`sectionClosing`); null for all others. */
  readonly closesSection: 'mark' | 'inert' | 'content' | null;
  /** Borders join the neighbours with the same key, up to a page line. */
  readonly groupKey: string;
  /** The fill runs through the space to a neighbour with the same key. Paint only. */
  readonly fillKey: string;
  readonly borders: BorderRoom;
}

/**
 * Flow height of the horizontal rules with their spaces. Which of them applies depends on the
 * neighbours, so the filler picks: the top rule or, in a group, the rule between; the bottom
 * rule only where the group ends. A rule counts in the fit of the line next to it.
 */
export interface BorderRoom {
  readonly top: number;
  readonly between: number;
  /** The part of `between` that drops at the top of a page. */
  readonly betweenGap: number;
  readonly bottom: number;
}

export interface NoteReference {
  readonly note: string;
  readonly offset: number;
  /** The line that holds the reference. The first part of the note goes on its page. */
  readonly line: number;
}

export interface ParagraphProfile {
  readonly kind: 'paragraph';
  readonly lines: LineProfile;
  readonly rules: BlockRules;
  readonly notes: readonly NoteReference[];
  /** Floats anchored here. A page with one runs its wrap search; others never do. */
  readonly anchors: readonly string[];
}

/** Sums over the blocks of a cell. Spaces between neighbours join as they do in the body. */
export interface CellSums {
  readonly height: number;
  /** Open space at both ends, which joins with the next run of blocks. */
  readonly spaceBefore: number;
  readonly spaceAfter: number;
  readonly notes: number;
  readonly anchors: number;
}

/** A cell goes on over a page by its blocks, exactly as the body does. */
export interface CellProfile {
  readonly cell: string;
  readonly insetTop: number;
  readonly insetBottom: number;
  /** A sequence, because one cell can hold a whole document. */
  readonly blocks: PersistentSequence<BlockBox, CellSums>;
}

export interface RowProfile {
  readonly row: string;
  /** Of the whole row, when it stands on one page. */
  readonly height: number;
  /** `w:trHeight` (ECMA-376 Part 1, 17.4.80). A split row applies it again to its parts. */
  readonly heightRule: { readonly rule: 'auto' | 'atLeast' | 'exact'; readonly value: number };
  readonly cells: readonly CellProfile[];
  readonly repeatsAsHeader: boolean;
  readonly cantSplit: boolean;
  readonly keepNext: boolean;
  /** The row takes part in a vertical merge, so it breaks only with its band. */
  readonly mergeBand: string | null;
  /** The notes that the cells refer to, in order. Their lines are in the cells' boxes. */
  readonly notes: readonly string[];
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

/**
 * The part of a block that one page shows, with what the filler decided at its edges. Space and
 * rules change at a page top and after a leading break, and with the neighbours. A reader takes
 * them from here and does not decide again.
 */
export interface BoxPart {
  readonly from: FlowPlace;
  /** Null when the block ends on this page. */
  readonly to: FlowPlace | null;
  /** The part of the space before that this page gives. */
  readonly spaceBefore: number;
  readonly opensWith: 'top' | 'between' | null;
  /** Flow height of the opening rule with its spaces, below `spaceBefore`; 0 without a rule. */
  readonly ruleRoom: number;
  /** The bottom rule ends the group here. False where the group or the block goes on. */
  readonly closesWithRule: boolean;
}

/** The records of today, for the part of a block that one page shows. Built on demand. */
export interface BoxContent {
  readonly box: BlockBox;
  fragment(part: BoxPart): ParagraphFragmentRecord | TableFragmentRecord;
}

export interface BoxStore {
  /** The box of a block at a width. Reuses the last one when input and reads are the same. */
  boxOf(input: BoxInput): BlockBox;
  contentOf(box: BlockBox): BoxContent;
  /** Drop contents far from the view. Profiles stay. */
  releaseContents(keep: (block: string) => boolean): void;
  readonly bytes: { readonly profiles: number; readonly contents: number };
}

/**
 * How a new box differs for pagination.
 * - `same`: every page keeps it.
 * - `offsets`: only model offsets moved, as after a key inside a line. Pages that hold the
 *   block whole keep it. Pages that it is split over are filled again, because their tokens
 *   name an offset in it.
 * - `different`: the pages that read the block are filled again.
 */
export type ProfileChange = 'same' | 'offsets' | 'different';

/** One block whose box was replaced, with what paint needs to patch it. */
export interface BoxChange {
  readonly story: string;
  readonly block: string;
  /** Null for a block that had no box before. */
  readonly before: BlockBox | null;
  readonly after: BlockBox;
  readonly profile: ProfileChange;
  /**
   * Lines `[from, toBefore)` became `[from, toAfter)`; lines outside look the same and may
   * only have moved. Absent: paint the whole block.
   */
  readonly lines?: { readonly from: number; readonly toBefore: number; readonly toAfter: number };
  /** For a table: the cells with new boxes, and those boxes. A key in a cell is one line here. */
  readonly cells?: readonly {
    readonly row: string;
    readonly cell: string;
    readonly boxes: readonly BoxChange[];
  }[];
}
