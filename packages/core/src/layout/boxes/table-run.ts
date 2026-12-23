// The rows of a table on ONE page, by the table paginator of the body flow
// (`table-flow-pagination.ts`). It opens where the page starts and pauses where the page ends.

import type { BlockFragmentRecord, TableFragmentRecord } from '../semantic-records.ts';
import type { TableFlowCursor, TablePageOpening } from '../table-flow-cursor.ts';
import { paginateTableInFlowSteps } from '../table-flow-pagination.ts';
import { leadingHeaderRows } from '../table-header-group-start.ts';
import type { TableResume } from '../table-page-restart.ts';
import type { ReadHorizon } from '../table-read-horizon.ts';
import type { TableAnchorFrames } from '../semantic-table.ts';
import type { TableVerticalAnchorFrames } from '../table-float-position.ts';
import type { TableContent } from './table-boxes.ts';

/** The place on the page, in its content box. */
export interface TableRunRoom extends Partial<TableFrames> {
  readonly y: number;
  readonly bottom: number;
  /** The same without the footnotes of the page; absent where they take no room. */
  readonly pageBottom?: number | undefined;
  /** The left edge of the column. */
  readonly x: number;
  /** The column whose floats the rows clear; absent where all floats of the page count. */
  readonly column?: number | undefined;
  /** Anything stands above the table on this page. */
  readonly pageHoldsContent: boolean;
  following(room: number): number | null | undefined;
  /** The row that opens the next page, when this page is known and only its records are asked. */
  readonly endsBefore?: string | undefined;
  /** The table above a positioned one in a stack ends here. */
  readonly stackTop?: number | undefined;
  /** Whether the anchor of a positioned table lets it break over pages. */
  readonly mayBreak?: boolean | undefined;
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
  /** What comes next asks for a new page. The next column does not do. */
  readonly newPage?: true;
  /** Text runs beside the last part of a positioned table that broke. */
  readonly wraps?: true;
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

/** The boxes that a positioned table measures from (`w:tblpPr`, ECMA-376 Part 1, 17.4.57). */
export interface TableFrames {
  readonly frames: TableAnchorFrames;
  readonly verticalFrames: TableVerticalAnchorFrames;
}

const framesIn = (place: Partial<TableFrames>): TableFrames => {
  const { frames, verticalFrames } = place;
  if (!frames || !verticalFrames) throw new Error('A positioned table without its frames');
  return { frames, verticalFrames };
};

/** What the paginator reads of a table wherever it stands. */
function cursorOf({ structure, deps, widthPt, memory }: TableContent) {
  const { rowBoxes } = memory;
  const { columnWidthsPt: cols, cellSpacingPt } = structure!;
  const grid = { cols, cellSpacingPt };
  const { displayMode, revisionAuthorFilter, compatibilityMode, styleCascade } = deps;
  return {
    columnWidth: () => widthPt,
    styleCascade,
    displayMode: displayMode ?? 'all-markup',
    ...(revisionAuthorFilter ? { revisionAuthorFilter } : {}),
    ...(compatibilityMode === undefined ? {} : { compatibilityMode }),
    deps,
    // On a page with floats the drawings of cells are on the page before their rows are finished.
    shiftAnchor: (paragraph, dy) => deps.onAnchorShift?.(paragraph, dy),
    rowBoxes: {
      heightOf: (row, left, rowDeps) => rowBoxes.heightOf(row, { ...grid, left }, rowDeps, deps),
      startsIn: (row, left, room, rowDeps, probe) =>
        rowBoxes.startsIn(row, { ...grid, left }, room, rowDeps, deps, probe),
      place: (row, left, top, rowDeps, asRepeat) =>
        rowBoxes.place(row, { ...grid, left }, top, rowDeps, deps, asRepeat),
    },
  } satisfies Partial<TableFlowCursor>;
}

/** Where a positioned table stands that leaves the text run. */
export interface WholeTablePlace extends TableFrames {
  /** The top of its anchor, and the left edge of the column. */
  readonly y: number;
  readonly x: number;
  /** How far another positioned table moves it aside. */
  readonly shiftX?: number;
  /** The table above it in a stack ends here. */
  readonly stackTop?: number;
}

/** All rows of a positioned table at its place, or null for a table without a row. */
export function wholeTable(
  content: TableContent,
  { y, x, frames, verticalFrames, shiftX = 0, stackTop }: WholeTablePlace
): TableFragmentRecord | null {
  if (!content.structure || content.structure.rows.length === 0) return null;
  let fragment: BlockFragmentRecord | null = null;
  const stays = (): never => {
    throw new Error('A positioned table that stands whole has no next page');
  };
  const { height } = verticalFrames.margin;
  const flow: TableFlowCursor = {
    ...cursorOf(content),
    cursorY: y,
    positionTextTable: true,
    positionShiftX: shiftX,
    ...(stackTop === undefined ? {} : { stackTop }),
    columnLeft: () => x,
    contentHeight: () => height,
    advanceColumn: stays,
    advancePage: stays,
    pageHoldsContent: () => true,
    regionHoldsContent: () => true,
    anchorFrames: () => frames,
    verticalAnchorFrames: () => verticalFrames,
    publishFragment: (published) => {
      fragment = published;
    },
  };
  content.begin('');
  const steps = paginateTableInFlowSteps(content.table, flow);
  while (!steps.next().done);
  return fragment as TableFragmentRecord | null;
}

/** The pagination of one table, page by page. `page` fills the next page, given its room. */
export interface TablePages {
  page(room: TableRunRoom, part: string): TableRun;
}

export function tablePages(content: TableContent, start: TableRunStart | null): TablePages {
  const { table, structure } = content;
  if (!structure || structure.rows.length === 0)
    return { page: ({ y }) => ({ fragment: null, y, next: null, through: Infinity }) };
  let room: TableRunRoom | null = null;
  const here = (): TableRunRoom => room!;
  const holdsContent = (top: number): boolean => here().pageHoldsContent || top > 0;
  let fragment: BlockFragmentRecord | null = null;
  let next: TableRun['next'] = null;
  let wraps = false;
  let newPage = false;
  let horizon: Pick<ReadHorizon, 'through'> | null = null;
  // The paginator advances after it paused, so the room is already that of the next page.
  const advance = (): void => {
    next = null;
    flow.cursorY = here().y;
  };
  const flow: TableFlowCursor = {
    ...cursorOf(content),
    cursorY: 0,
    columnLeft: () => here().x,
    flowColumn: () => here().column,
    contentHeight: () => here().bottom,
    unreservedContentHeight: () => here().pageBottom ?? here().bottom,
    advanceColumn: advance,
    // Its own function: `movesOn` tells the two apart.
    advancePage: () => advance(),
    pageHoldsContent: holdsContent,
    regionHoldsContent: holdsContent,
    anchorFrames: () => framesIn(here()).frames,
    verticalAnchorFrames: () => framesIn(here()).verticalFrames,
    publishFragment: (published, wrapsBeside) => {
      fragment = published;
      wraps = wrapsBeside === true;
    },
    followingKeepOpening: (height) => here().following(height),
    get endsBefore() {
      return here().endsBefore;
    },
    get stackTop() {
      return here().stackTop;
    },
    leavesPage: (opening, asksPage) => {
      next = opening;
      newPage = asksPage === true;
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
      wraps = false;
      newPage = false;
      content.begin(part);
      const opens = run();
      const placed = fragment as TableFragmentRecord | null;
      return {
        ...{ fragment: placed, y: flow.cursorY, next: opens, through: lastRead(placed, opens) },
        ...(wraps ? { wraps: true as const } : {}),
        ...(opens && newPage ? { newPage: true as const } : {}),
      };
    },
  };
}
