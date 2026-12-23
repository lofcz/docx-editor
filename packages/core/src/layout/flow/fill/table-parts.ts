// What the text run asks of a table, and what it tells it.

import type { TableRowFragmentRecord } from '../../semantic-records.ts';
import type { TableProfile } from '../../boxes/block-box.ts';
import type { FlowPlace } from '../flow-token.ts';
import type { BoxPart } from '../../boxes/block-box.ts';
import type { FlowBlock } from '../page-filler.ts';
import type { TableBeside } from './floats/table-beside.ts';
import type { PositionedRun } from './floats/table-positioned.ts';
import type { NoteRoom } from './page-parts.ts';

export interface TableRoom {
  /** The left edge of the column. */
  readonly x: number;
  /** Where the table starts, and the last place for a row, in the page's content box. */
  readonly y: number;
  readonly bottom: number;
  /** The same without the footnotes of the page. A row that has to stay whole may use it. */
  readonly pageBottom: number;
  /** The footnotes of the page, which the rows ask for their references. */
  readonly notes: NoteRoom | null;
  /** Anything stands above the table on this page. */
  readonly pageHoldsContent: boolean;
  /** Space after the block above. */
  readonly spaceAfter: number;
  /** Set on a page with floats, and for a table whose cells anchor some. */
  readonly beside: TableBeside | null;
  /** Set for a positioned table that breaks over pages. */
  readonly positioned: PositionedRun | null;
  /**
   * What the content after the table needs to open, for a last row that keeps with it. `room` is
   * the height below that row. Undefined when nothing follows, null when it has no price.
   */
  following(room: number): number | null | undefined;
}

export interface TablePlaced {
  /** Null when nothing of the table stands here: the page ends at `end`. */
  readonly part: BoxPart | null;
  /** Where the flow goes on below the table. */
  readonly y: number;
  /** Where the next page goes on, or null when the table is complete. */
  readonly end: FlowPlace | null;
  /** The table goes on on a new page, not in the next column. */
  readonly newPage?: true;
  /** The content after the table starts on the next page although it might fit here. */
  readonly endsPage: boolean;
  /** A keep rule moved the start of the table. */
  readonly moved: boolean;
}

/** What a chain that reaches a table needs of it. */
export interface TableOpening {
  /** Header rows and the opening of the body rows. */
  readonly height: number;
  /** All rows, when every body row keeps with the next: the chain goes on below the table. */
  readonly throughHeight?: number;
  /** The first row starts a page, so the chain ends above the table. */
  readonly breaksPage?: boolean;
}

export interface TableRules {
  fill(
    block: FlowBlock,
    profile: TableProfile,
    from: FlowPlace | null,
    room: TableRoom
  ): TablePlaced;
  /** Null when the table has no price. */
  openingOf(profile: TableProfile, pageHeight: number): TableOpening | null;
}

/** Whether a line of the rows stands over a float, for want of room below it. */
export function holdsLineOverFloat(
  rows: readonly Pick<TableRowFragmentRecord, 'cells'>[] | undefined
): boolean {
  return (rows ?? []).some(({ cells }) =>
    cells.some(({ blocks }) =>
      blocks.some((block) =>
        block.kind === 'table'
          ? holdsLineOverFloat(block.rows)
          : // Only the first line of a part on a page can: the page has no room for more.
            block.lines[0]?.overFloat === true
      )
    )
  );
}
