// How the parts of one page share it: text in columns, notes at the foot, floats beside the text.
//
// `fillColumn` runs text down one column. The page puts columns, sections and notes together.
// Notes and floats never look into the text run, and the text run knows them only through
// `PageRoom`. All of them keep the promises in `../page-filler.ts`: in one page notes are only
// added, room only shrinks, and a float that moves earlier lines makes the page fill once more.

import type { CarriedFloat, CarriedNote, FlowPlace, FlowToken } from '../flow-token.ts';
import type {
  BlockCursor,
  FlowBlock,
  LinesBeside,
  PageContent,
  PlacedBox,
} from '../page-filler.ts';
import type { NoteReference } from '../../boxes/block-box.ts';

/** Where text runs, relative to the page's content box. */
export interface ColumnRegion {
  readonly section: string;
  readonly column: number;
  readonly x: number;
  readonly width: number;
  readonly top: number;
  /** Without notes. A balanced column, or one above another section, ends above the page's end. */
  readonly bottom: number;
  /** Nothing stands above on this page, so the rules for a page top hold. */
  readonly opensPage: boolean;
  /**
   * The column before could not hold the first block of this run, so the block does not ask
   * again whether it moves on as a whole.
   */
  readonly arrivesMoved: boolean;
}

export interface ColumnFill {
  readonly end: FlowToken;
  /**
   * 'refill': the notes took room that a block above the end was placed for, so that what keeps
   * with the end stands wrong. The page is filled again (`NoteRoom.refillAbove`).
   */
  readonly why: 'full' | 'page-break' | 'column-break' | 'section' | 'story' | 'refill';
  readonly placed: readonly PlacedBox[];
  /** Below the last part, with its space after. */
  readonly bottom: number;
  readonly retreats: PageContent['retreats'];
}

/** Where a line or a row with note references stands, relative to the page's content box. */
export interface ReferencePlace {
  readonly top: number;
  /**
   * The whole line, with the spacing below it, and with the space after the paragraph when it is
   * the last line. A note starts below that, not below the part that has to fit on a page.
   */
  readonly bottom: number;
  /** The same without the spacing below the line, where the mode lets it reach into the notes. */
  readonly fit: number;
  /**
   * The bottom of the least text that has to stay with the line: the rest of an opening pair, of
   * a paragraph that keeps its lines, and the opening of the block that it keeps with. When a
   * note goes on over the page, the text of this page ends here.
   */
  readonly opening: number;
  /** The top of the block's part on this page. */
  readonly blockTop: number;
  /** False for the first line of a page: the next page would offer it no more room. */
  readonly movable: boolean;
  /** The second line of a paragraph that keeps two lines together and opens here. */
  readonly isPair: boolean;
  readonly isRow?: true;
}

/** Notes at the foot of the page being filled. It starts with the notes that the token carries. */
export interface NoteRoom {
  /** Where the text has to end now, relative to the page's content box. It only moves up. */
  readonly bottom: number;
  /**
   * The page refers to a footnote. From compatibility mode 15 on, the spacing below a line and
   * the space after a paragraph then have to fit above the notes. In older modes this holds only
   * for a paragraph that refers to a note itself.
   */
  readonly cites: boolean;
  /**
   * Asked before a line, or a row, with `references` stands. 'move': the first part of a note
   * finds no room, so the line opens the next page. 'stay': its notes are on this page. When one
   * of them goes on over the page, no text follows `opening`.
   */
  admit(references: readonly NoteReference[], place: ReferencePlace): 'stay' | 'move';
  /** A state to go back to, when a keep rule takes lines from the page again. */
  mark(): unknown;
  reset(mark: unknown): void;
  /**
   * Text of the page ends here: `fit` for the bottom margin, `flow` with the spacing below it.
   * Every column says so when it ends.
   */
  textEnds(fit: number, flow: number): void;
  /**
   * The text of this page has to end above `limit`, and the page is filled again. The limit
   * only moves up, so this ends, and it is not known outside the page.
   */
  refillAbove(limit: number): void;
  /** The text is placed. Notes that go on from an earlier page take what is left. */
  close(): { readonly placed: PageContent['notes']; readonly rest: readonly CarriedNote[] };
}

/** Floats on the page being filled. It starts with the floats that the token carries. */
export interface FloatRoom {
  /** The lines from `from` on with their top at `y`. The box's own lines where no float reaches. */
  linesOf(block: FlowBlock, from: FlowPlace, y: number, region: ColumnRegion): LinesBeside;
  /**
   * The block is a frame or a positioned table, so it leaves the text run. The run goes on with
   * the next block, with its place and its space after unchanged.
   */
  takes(block: FlowBlock, y: number, region: ColumnRegion): boolean;
  /**
   * The paragraph starts at `y` and its floats go on the page.
   * - 'stays': nothing above it changes.
   * - 'refill': one of them moves lines above. The page is filled again with it known from the
   *   start, once for each float at most.
   * - 'moves': the paragraph goes to the next column or page with its object.
   */
  anchor(block: FlowBlock, y: number, region: ColumnRegion): 'stays' | 'refill' | 'moves';
  close(): { readonly placed: PageContent['floats']; readonly rest: readonly CarriedFloat[] };
}

export interface PageRoom {
  /** Null on a page of a story without notes. */
  readonly notes: NoteRoom | null;
  /** Null where no float is anchored near. */
  readonly floats: FloatRoom | null;
}

/** Text down one column, from a token to the first place that does not fit. */
export type FillColumn = (
  start: FlowToken,
  cursor: BlockCursor,
  region: ColumnRegion,
  room: PageRoom
) => ColumnFill;
