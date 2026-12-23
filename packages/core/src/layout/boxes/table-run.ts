// The rows of a table on ONE page, by the table paginator of the body flow
// (`table-flow-pagination.ts`). It opens where the page starts and pauses where the page ends.

import type { BlockFragmentRecord, TableFragmentRecord } from '../semantic-records.ts';
import type { TableFlowCursor, TablePageOpening } from '../table-flow-cursor.ts';
import { paginateTableInFlowSteps } from '../table-flow-pagination.ts';
import { leadingHeaderRows } from '../table-header-group-start.ts';
import type { TableResume } from '../table-page-restart.ts';
import type { ReadHorizon } from '../table-read-horizon.ts';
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
  /** The last row that the decisions of this page read; no end when they read past the table. */
  readonly through: number;
}

const ordinals = new WeakMap<object, Map<string, number>>();
/** The place of every row. The paginator counts rows as it places them, which gives the same. */
export function rowOrdinals(
  structure: NonNullable<TableContent['structure']>
): Map<string, number> {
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
    return { page: ({ y }) => ({ fragment: null, y, next: null, through: Infinity }) };
  const { rowBoxes } = content.memory;
  const grid = { cols: structure.columnWidthsPt, cellSpacingPt: structure.cellSpacingPt };
  let room: TableRunRoom | null = null;
  const here = (): TableRunRoom => room!;
  const holdsContent = (top: number): boolean => here().pageHoldsContent || top > 0;
  let fragment: BlockFragmentRecord | null = null;
  let next: TableRun['next'] = null;
  let horizon: Pick<ReadHorizon, 'through'> | null = null;
  // The paginator advances after it paused, so the room is already that of the next page.
  const advance = (): void => {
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
    // On a page with floats the drawings of cells are on the page before their rows are finished.
    shiftAnchor: (paragraph, dy) => deps.onAnchorShift?.(paragraph, dy),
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
    rowBoxes: {
      heightOf: (row, left, rowDeps) => rowBoxes.heightOf(row, { ...grid, left }, rowDeps, deps),
      place: (row, left, top, rowDeps, asRepeat) =>
        rowBoxes.place(row, { ...grid, left }, top, rowDeps, deps, asRepeat),
    },
    readsRows: (read) => {
      horizon = read;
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
    for (;;) {
      if (steps.next().done) return null;
      if (next) return next;
    }
  };
  // The paginator tells what it reads of the body rows. It reads the header rows in any case.
  const headers = leadingHeaderRows(structure).length;
  /** The header rows, those of the page, the one that did not fit, and the row after it. */
  const lastRead = (placed: TableFragmentRecord | null, opens: TableRun['next']): number => {
    if (opens === null) return Infinity;
    const at = rowOrdinals(structure);
    const last = opens === 'table' ? placed?.rows.at(-1)?.id : opens.row.id;
    const { through } = (horizon as Pick<ReadHorizon, 'through'> | null) ?? { through: 0 };
    return Math.max(headers, through, ((last === undefined ? undefined : at.get(last)) ?? 0) + 1);
  };
  return {
    page(given, part) {
      if (!room) flow.cursorY = given.y;
      room = given;
      fragment = null;
      content.begin(part);
      const opens = run();
      const placed = fragment as TableFragmentRecord | null;
      return { fragment: placed, y: flow.cursorY, next: opens, through: lastRead(placed, opens) };
    },
  };
}
