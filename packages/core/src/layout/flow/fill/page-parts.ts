// How the parts of one page share it: text in columns, notes at the foot, floats beside the text.
//
// `fillColumn` runs text down one column. The page puts columns, sections and notes together.
// Notes and floats never look into the text run, and the text run knows them only through
// `PageRoom`. All of them keep the promises in `../page-filler.ts`: in one page notes are only
// added, room only shrinks, and a float that moves earlier lines makes the page fill once more.

import type { FlowPlace, FlowToken } from '../flow-token.ts';
import type { BlockCursor, FlowBlock, PageContent, PlacedBox } from '../page-filler.ts';
import type { LineProfile, NoteReference } from '../../boxes/block-box.ts';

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
}

export interface ColumnFill {
  readonly end: FlowToken;
  readonly why: 'full' | 'page-break' | 'column-break' | 'section' | 'story';
  readonly placed: readonly PlacedBox[];
  /** Below the last part, with its space after. */
  readonly bottom: number;
  readonly retreats: PageContent['retreats'];
}

/** Notes at the foot of the page being filled. It starts with the notes that the token carries. */
export interface NoteRoom {
  /** The height at the foot of the page once `references` also have their first part there. */
  heightWith(references: readonly NoteReference[]): number;
  /** Their line or row stands on this page. */
  take(references: readonly NoteReference[]): void;
  /** A state to go back to, when a keep rule takes lines from the page again. */
  mark(): unknown;
  reset(mark: unknown): void;
}

/** Lines of one paragraph beside the floats of the page. */
export interface LinesBeside {
  readonly lines: LineProfile;
  /** Empty height above each line, where no text fits beside a float. */
  readonly skips: ArrayLike<number> | null;
}

/** Floats on the page being filled. It starts with the floats that the token carries. */
export interface FloatRoom {
  /** The lines from `from` on with their top at `y`. The box's own lines where no float reaches. */
  linesOf(block: FlowBlock, from: FlowPlace, y: number, region: ColumnRegion): LinesBeside;
  /**
   * The paragraph starts at `y` and its floats go on the page. False: one of them moves lines
   * above it, and the page is filled again with that float known from the start.
   */
  anchor(block: FlowBlock, y: number, region: ColumnRegion): boolean;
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
