// The rows of a table on ONE page, by the table paginator of the body flow
// (`table-flow-pagination.ts`). It opens where the page starts and stops where the page ends.

import { drainLayoutSteps } from '../layout-steps.ts';
import type { BlockFragmentRecord, TableFragmentRecord } from '../semantic-records.ts';
import type { TableFlowCursor, TablePageOpening } from '../table-flow-cursor.ts';
import { paginateTableInFlowSteps } from '../table-flow-pagination.ts';
import type { TableResume } from '../table-page-restart.ts';
import type { TableContent } from './table-boxes.ts';

/** The place on the page, in its content box. */
export interface TableRunRoom {
  readonly y: number;
  readonly bottom: number;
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

/** Ends the pagination where the page ends. */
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

export function runTableOnPage(
  content: TableContent,
  start: TableRunStart | null,
  room: TableRunRoom,
  part: string
): TableRun {
  const { table, structure, deps, widthPt } = content;
  if (!structure || structure.rows.length === 0) return { fragment: null, y: room.y, next: null };
  content.begin(part);
  const end = new PageEnd();
  const endPage = (): never => {
    throw end;
  };
  const holdsContent = (top: number): boolean => room.pageHoldsContent || top > 0;
  let fragment: BlockFragmentRecord | null = null;
  let next: TablePageOpening | null = null;
  const flow: TableFlowCursor = {
    cursorY: room.y,
    columnWidth: () => widthPt,
    columnLeft: () => room.x,
    contentHeight: () => room.bottom,
    advanceColumn: endPage,
    advancePage: endPage,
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
    followingKeepOpening: (height) => room.following(height),
    endsBefore: room.endsBefore,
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
  const placed = (): TableFragmentRecord | null => fragment as TableFragmentRecord | null;
  try {
    drainLayoutSteps(paginateTableInFlowSteps(table, flow));
  } catch (error) {
    if (error !== end) throw error;
    return { fragment: placed(), y: flow.cursorY, next: next ?? 'table' };
  }
  return { fragment: placed(), y: flow.cursorY, next: null };
}
