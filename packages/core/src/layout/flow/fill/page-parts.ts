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
import type { LineProfile, NoteReference } from '../../boxes/block-box.ts';
import type { TableBeside } from './floats/table-beside.ts';
import type { PendingLine } from '../../pending-line.ts';

/** Where text runs, relative to the page's content box. */
export interface ColumnRegion {
  readonly section: string;
  readonly column: number;
  readonly x: number;
  readonly width: number;
  readonly top: number;
  /** Without notes. A balanced column, or one above another section, ends above the page's end. */
  readonly bottom: number;
  /** The lower edge of the sheet. */
  readonly edge: number;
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
  /**
   * The row is taller than a page and stays whole (compatibility modes below 15): the first line
   * of its first note stands over it at the foot of the page, and the rest goes on.
   */
  readonly overflows?: true;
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

/** Where a paragraph, or the rest of it, starts beside the floats of its page. */
export interface BesidePlace {
  /** The model offset of the first line, and whether that line opens the paragraph. */
  readonly offset: number;
  readonly opens: boolean;
  /** The top of the first line, below the space and the rule above it. */
  readonly top: number;
  readonly spaceBefore: number;
  readonly ruleRoom: number;
  /** The space before with what the block above takes away, also where a page top drops it. */
  readonly joined: number;
}

/** The lines of one paragraph for one page. Lines are counted from the start of the run. */
export interface ParagraphBeside extends Omit<LinesBeside, 'skips'> {
  readonly broken: readonly PendingLine[];
  readonly notes: readonly NoteReference[];
  /** The lines as the keep rules count them: each as tall as the floats that it anchors ask. */
  priced(): LineProfile;
  /** The empty height above a line whose top would be `y`, in the order that lines are placed. */
  skipBefore(line: number, y: number): number;
  /** What the first line needs from `y` on, with the floats that it has to clear. */
  openingExtent(y: number, tail: number): number;
  /** What of that skip counts when the line has to fit. */
  fitSkip(line: number, skip: number): number;
  /** A wrapping object of the line cannot end on this page, so the line goes on with it. */
  leaves(line: number, y: number, skip: number): boolean;
  /** The line moves on only because of a float that stays on this page. */
  clearsElsewhere(line: number, y: number, skip: number): boolean;
}

/** Floats on the page being filled. It starts with the floats that the token carries. */
export interface FloatRoom {
  /** Text frames wait for the next block of the run, which anchors them. */
  readonly waits: boolean;
  /** Below all drop caps of the page. The next section on the sheet starts there or lower. */
  readonly capsBottom: number;
  /**
   * The frames that wait stand at `y`: at a table, or with '' at the end of their section, where
   * nothing anchors them. The answer as for `anchor`.
   */
  settle(anchor: string, y: number, region: ColumnRegion): 'stays' | 'refill';
  /** The lines beside the floats of the page, or null where the box's own lines hold. */
  beside(block: FlowBlock, place: BesidePlace, region: ColumnRegion): ParagraphBeside | null;
  /** The same lines as `priced`, of a paragraph ahead whose text would start at `y`. */
  linesAhead(block: FlowBlock, y: number, region: ColumnRegion): LineProfile | null;
  /** The paragraph left this page with its float once, so it does not come back. */
  bars(block: FlowBlock): boolean;
  /**
   * The block is a frame or a positioned table, so it leaves the text run. The run goes on with
   * the next block, with its place and its space after unchanged.
   */
  takes(block: FlowBlock, y: number, region: ColumnRegion): boolean;
  /**
   * A part of a paragraph stands on the page, and the floats that its lines anchor go with it.
   * - 'again': the part has to break around its own floats, so the paragraph is placed again.
   * - 'refill': one of them moves lines above. The page is filled again with it known from the
   *   start, once for each float at most.
   */
  anchor(
    block: FlowBlock,
    part: PlacedBox,
    bottom: number,
    region: ColumnRegion
  ): 'stays' | 'again' | 'refill';
  /**
   * What a table needs beside the floats of the page, or for those that its cells anchor. Null
   * when it stands as on a page without any.
   */
  tableBeside(block: FlowBlock, region: ColumnRegion): TableBeside | null;
  /** The rows of a table stand on the page from `top` to `bottom`. The answer as for `anchor`. */
  anchorTable(
    block: FlowBlock,
    top: number,
    bottom: number,
    region: ColumnRegion
  ): 'stays' | 'again' | 'refill';
  /** A state to go back to, when a region is filled again. */
  mark(): unknown;
  reset(mark: unknown): void;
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
