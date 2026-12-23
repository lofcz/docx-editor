// The rows of a table on ONE page, by the table paginator of the body flow
// (`table-flow-pagination.ts`). It opens where the page starts and pauses where the page ends.

import type { BlockFragmentRecord, TableFragmentRecord } from '../semantic-records.ts';
import type { TableFlowCursor, TablePageOpening } from '../table-flow-cursor.ts';
import { paginateTableInFlowSteps } from '../table-flow-pagination.ts';
import type { TableResume } from '../table-page-restart.ts';
import type { TableContent } from './table-boxes.ts';

/** The place on the page, in its content box. */
export interface TableRunRoom {
  readonly y: number;
  readonly bottom: number;
  /** The same without the footnotes of the page; absent where they take no room. */
  readonly pageBottom?: number | undefined;
  /** The left edge of the column. */
  readonly x: number;
  /** Anything stands above the table on this page. */
  readonly pageHoldsContent: boolean;
  following(room: number): number | null | undefined;
  /** The row that opens the next page, when this page is known and only its records are asked. */
  readonly endsBefore?: string | undefined;
}

/** The rows that opened on earlier pages, by what the token says of them. */
export type TableRunStart = Omit<TableResume, 'ordinals' | 'readThrough' | 'fragmentsForRow'>;

export interface TableRun {
  /** Null when no row stands on this page. */
  readonly fragment: TableFragmentRecord | null;
  /** Where the flow goes on below the table. */
  readonly y: number;
  /**
   * What opens the next page: the table as a whole, a row, or nothing when the table is
   * complete.
   */
  readonly next: 'table' | TablePageOpening | null;
}

/** Ends the pagination of a table that moves on before a row of it stands on the page. */
class PageEnd extends Error {}

const ordinals = new WeakMap<object, Map<string, number>>();
/** The place of every row. The paginator counts rows as it places them, which gives the same. */
function rowOrdinals(structure: NonNullable<TableContent['structure']>): Map<string, number> {
  let known = ordinals.get(structure);
  if (!known) {
    known = new Map(structure.rows.map(({ id }, at) => [id, at]));
    ordinals.set(structure, known);
  }
  return known;
}

const noFrames = (): never => {
  throw new Error('A positioned table does not stand in the text run');
};

/** The pagination of one table, page by page. `page` fills the next page, given its room. */
export interface TablePages {
  page(room: TableRunRoom, part: string): TableRun;
}

export function tablePages(content: TableContent, start: TableRunStart | null): TablePages {
  const { table, structure, deps, widthPt } = content;
  if (!structure || structure.rows.length === 0)
    return { page: ({ y }) => ({ fragment: null, y, next: null }) };
  let room: TableRunRoom | null = null;
  const here = (): TableRunRoom => room!;
  const end = new PageEnd();
  const holdsContent = (top: number): boolean => here().pageHoldsContent || top > 0;
  let fragment: BlockFragmentRecord | null = null;
  let next: TablePageOpening | null = null;
  // The paginator advances after it paused, so the room is already that of the next page.
  const advance = (): void => {
    if (!next) throw end;
    next = null;
    flow.cursorY = here().y;
  };
  const flow: TableFlowCursor = {
    cursorY: 0,
    columnWidth: () => widthPt,
    columnLeft: () => here().x,
    contentHeight: () => here().bottom,
    unreservedContentHeight: () => here().pageBottom ?? here().bottom,
    advanceColumn: advance,
    advancePage: advance,
    pageHoldsContent: holdsContent,
    regionHoldsContent: holdsContent,
    anchorFrames: noFrames,
    verticalAnchorFrames: noFrames,
    styleCascade: deps.styleCascade,
    displayMode: deps.displayMode ?? 'all-markup',
    ...(deps.revisionAuthorFilter ? { revisionAuthorFilter: deps.revisionAuthorFilter } : {}),
    ...(deps.compatibilityMode === undefined ? {} : { compatibilityMode: deps.compatibilityMode }),
    deps,
    // Drawings of cells are placed with the page, from the finished rows.
    shiftAnchor: () => {},
    publishFragment: (published) => {
      fragment = published;
    },
    followingKeepOpening: (height) => here().following(height),
    get endsBefore() {
      return here().endsBefore;
    },
    leavesPage: (opening) => {
      next = opening;
    },
    ...(start
      ? {
          resume: {
            ...start,
            ordinals: rowOrdinals(structure),
            readThrough: -1,
            fragmentsForRow: 0,
          },
        }
      : {}),
  };
  const steps = paginateTableInFlowSteps(table, flow);
  const run = (): TableRun['next'] => {
    try {
      for (;;) {
        if (steps.next().done) return null;
        if (next) return next;
      }
    } catch (error) {
      if (error !== end) throw error;
      return 'table';
    }
  };
  return {
    page(given, part) {
      if (!room) flow.cursorY = given.y;
      room = given;
      fragment = null;
      content.begin(part);
      const opens = run();
      return { fragment: fragment as TableFragmentRecord | null, y: flow.cursorY, next: opens };
    },
  };
}
