// Where a table ends on a page, for the text run.
//
// The row rules are those of the table paginator, which runs for this page alone
// (`boxes/table-run.ts`). A table that fits as a whole takes no run: its height says so.
//
// Every page follows from its token. A run that paused at the end of the page before gives the
// same rows without opening the table again, so pages that are filled in order go on with it. A
// page from the same place in the same room is kept (`boxes/table-memory.ts`).

import { hasCompatibilityRule } from '../../compatibility/compatibility-rules.ts';
import { ownMarkReferences } from '../../boxes/own-mark-references.ts';
import { isCarriedHeadRow, withCarriedHeads } from '../../table-carried-head-row.ts';
import { tableContentOf, type TableContent } from '../../boxes/table-boxes.ts';
import { keepRun, keptRun } from '../../boxes/table-memory.ts';
import {
  rowOrdinals,
  type TableFrames,
  tablePages,
  type TablePages,
  type TableRun,
  type TableRunRoom,
  type TableRunStart,
} from '../../boxes/table-run.ts';
import { isOutOfFlowFragment } from '../../fragment-flow.ts';
import type { TableFragmentRecord, TableRowFragmentRecord } from '../../semantic-records.ts';
import { readTableStructure, type SemanticTableRow } from '../../semantic-table.ts';
import { measureRowHeight } from '../../semantic-table-layout.ts';
import { shiftBlocks } from '../../table-fragment-finalize.ts';
import type { TablePageOpening } from '../../table-flow-cursor.ts';
import { leadingHeaderRows, type HeaderGroupStart } from '../../table-header-group-start.ts';
import { rowKeepsWithNext as recordKeepsWithNext } from '../../note-table-reference-band.ts';
import { rowKeepsWithNext, rowStartsPage, tableKeepOpening } from '../../table-row-keeps.ts';
import {
  sameFlowPlace,
  type FlowPlace,
  type RowsBeside,
  type TableCarry,
  type TableSince,
} from '../flow-token.ts';
import { contentBeside, type TableBeside } from './floats/table-beside.ts';
import { contentInRun, type PositionedRun } from './floats/table-positioned.ts';
import type { FlowRules } from './flow-rules.ts';
import { PageFaultError } from './page-fault.ts';
import type { TablePlaced, TableRoom, TableRules } from './table-parts.ts';
import { citesNotes, noteReferencesOfRow, type RowReference } from './table-notes.ts';
import { rowCursors, rowPlaces, type NestedRows } from './table-places.ts';

/** Two heights that differ by less are the same height. */
const SAME_HEIGHT = 0.001;

/** Header rows that a page break moves into the body's rows (`headerGroupStart`). */
const ordinary = (start: HeaderGroupStart): boolean =>
  start === 'ordinary' || start === 'ordinary-next-page' || start === 'whole-rows';

export const tableRules = (rules: FlowRules): TableRules => ({
  fill: (block, profile, from, room) => {
    const own = tableContentOf(profile);
    const { beside, positioned } = room;
    const placed = beside ? contentBeside(own, beside) : own;
    const content = positioned ? contentInRun(placed, positioned) : placed;
    const mark = room.notes?.mark();
    const whole = from?.row ? null : wholeAt(content, room);
    if (whole) {
      const cites = room.notes !== null && citesNotes(content.table);
      if (!cites || !limitOfNotes(whole.fragment, content, room, room, rules))
        return placedOf(block.id, from, whole, null);
      room.notes!.reset(mark);
    }
    return filled(block.id, content, from, room, rules);
  },
  openingOf: (profile, pageHeight) => {
    const { table, deps, widthPt } = tableContentOf(profile);
    const { styleCascade, compatibilityMode, displayMode, revisionAuthorFilter } = deps;
    return tableKeepOpening(
      { kind: 'table', table },
      {
        width: widthPt,
        styleCascade,
        compatibilityMode,
        displayMode: displayMode ?? 'all-markup',
        authorFilter: revisionAuthorFilter,
      },
      pageHeight,
      deps
    );
  },
});

/** A table that a page held whole, and where it stood. */
interface Whole {
  readonly x: number;
  readonly y: number;
  readonly run: TableRun;
}
const wholes = new WeakMap<TableContent, Whole>();

/**
 * The table where a page held it whole before, moved to its place on this one. A page holds it
 * when its height fits: the rows ask for nothing else, or `staysWhole` says so.
 */
function wholeAt(content: TableContent, { x, y, bottom }: TableRoom): TableRun | null {
  const whole = wholes.get(content);
  if (!whole || whole.x !== x) return null;
  const { run } = whole;
  const end = run.y + y - whole.y;
  if (end > bottom) return null;
  if (y === whole.y || !run.fragment) return run;
  const fragment = shiftBlocks([run.fragment], y - whole.y)[0] as TableFragmentRecord;
  const moved = { ...run, fragment, y: end };
  wholes.set(content, { x, y, run: moved });
  return moved;
}

/**
 * Only the height of the table decides whether a page holds it, once it has held it. The text of
 * a vertical merge (`w:vMerge`) also asks how much room its rows have down to the page end.
 */
function staysWhole({ structure, deps }: TableContent): boolean {
  const { styleCascade, compatibilityMode } = deps;
  const last = structure?.rows.at(-1);
  return (
    last !== undefined &&
    !structure!.float &&
    !structure!.rows.some(({ cells }) => cells.some(({ vMergeContinue }) => vMergeContinue)) &&
    !rowKeepsWithNext(last, styleCascade) &&
    !structure!.rows.some((_, at) => rowStartsPage(structure!, at, styleCascade, compatibilityMode))
  );
}

/** A table that paused at the end of a page, and can go on below it. */
interface Paused {
  readonly end: FlowPlace;
  readonly x: number;
  readonly pages: TablePages;
}
const pausedTables = new WeakMap<TableContent, Paused>();

const opens = ({ next }: TableRun, row: string): boolean =>
  next !== null && next !== 'table' && !next.cursors && next.row.id === row;

function filled(
  block: string,
  content: TableContent,
  from: FlowPlace | null,
  room: TableRoom,
  rules: FlowRules
): TablePlaced {
  const x = room.x + content.insetPt;
  const name = nameOf(from);
  const { positioned } = room;
  const column = room.beside?.column;
  const frames = positioned && {
    ...{ frames: positioned.frames, verticalFrames: positioned.verticalFrames },
    mayBreak: positioned.rules.pinnedBreakAllowed?.(content.table.id),
    stackTop: positioned.stackTop,
  };
  let { run, pages } = runOf(content, name, from, { ...room, ...frames, x, column });
  let limit: RowLimit = { bottom: room.bottom };
  if (room.notes && citesNotes(content.table)) {
    const mark = room.notes.mark();
    for (;;) {
      const tighter = limitOfNotes(run.fragment, content, room, limit, rules);
      if (!tighter) break;
      // A row that was asked to leave has left, so the same answer twice would never end.
      if (tighter.bottom >= limit.bottom && tighter.endsBefore === limit.endsBefore)
        throw new PageFaultError(
          'table-notes-ask-again',
          `The notes of table ${block} ask twice for row ${tighter.endsBefore}`
        );
      limit = tighter;
      room.notes.reset(mark);
      ({ run, pages } = runOf(content, name, from, { ...room, ...limit, ...frames, x, column }));
    }
  }
  const { next } = run;
  const end: FlowPlace | null =
    next === null
      ? null
      : next === 'table'
        ? { block, offset: 0 }
        : {
            ...{ block, offset: 0 },
            row: rowPlace(content, next, from, run.fragment, { ...room, ...limit }, rules),
          };
  if (end?.row && pages) pausedTables.set(content, { end, x, pages });
  if (!end && !from?.row && staysWhole(content)) wholes.set(content, { x: room.x, y: room.y, run });
  return placedOf(block, from, run, end, room.positioned);
}

/** The page from `from` in `room`: the one kept, or a new one with the table that it opened. */
function runOf(
  content: TableContent,
  name: string,
  from: FlowPlace | null,
  room: TableRunRoom
): { readonly run: TableRun; readonly pages: TablePages | null } {
  const kept = keptRun(content.memory, name, from, room);
  if (kept) return { run: kept, pages: null };
  const paused = pausedTables.get(content);
  const goesOn = from?.row && paused?.x === room.x && sameFlowPlace(paused.end, from);
  // A run goes on once. Another page from the same place opens the table again.
  if (goesOn) pausedTables.delete(content);
  const pages = goesOn ? paused.pages : openedAt(content, from, room);
  const { carried, row } = from?.row ?? {};
  const first = carried?.since ? carried.since.from?.row : row;
  const at = first === undefined ? 0 : (rowOrdinals(content.structure!).get(first) ?? 0);
  const run = keepRun(content.memory, name, from, room, at, (place) => pages.page(place, name));
  return { run, pages };
}

/** What footnotes leave the rows of a page. Each search step makes it tighter, so it ends. */
interface RowLimit {
  readonly bottom: number;
  /** The row whose note finds no room here. */
  readonly endsBefore?: string;
}

/**
 * Puts the notes of the placed rows on the page. Answers a tighter limit when a row has to leave
 * the page with its note, or to end higher above it, and null when the rows stay as they are.
 */
function limitOfNotes(
  fragment: TableFragmentRecord | null,
  { table, deps, structure }: TableContent,
  { notes, pageHoldsContent, pageBottom }: TableRoom,
  limit: RowLimit,
  { compatibilityMode }: FlowRules
): RowLimit | null {
  if (!fragment || !notes) return null;
  const { rows, box } = fragment;
  const ownMarks = ownMarkReferences(table, deps.displayMode, deps.revisionAuthorFilter);
  const repeats = rows.reduce((sum, row) => sum + (row.isHeaderRow ? row.box.height : 0), 0);
  let opensPart = true;
  let carried: TableRowFragmentRecord[] = [];
  for (const [at, row] of rows.entries()) {
    if (row.isHeaderRepeat) continue;
    // Text of a merge from the page before breaks together with the row that it stands beside.
    if (isCarriedHeadRow(row)) {
      carried.push(row);
      continue;
    }
    const above = rows[at - 1];
    const movable = opensPart ? pageHoldsContent : !!above && !recordKeepsWithNext(above);
    const keepsStart = !opensPart && !!above && !above.isHeaderRow && recordKeepsWithNext(above);
    const place = { blockTop: opensPart ? box.y : row.box.y, movable, keepsStart };
    opensPart = false;
    const whole = withCarriedHeads(carried, row);
    carried = [];
    const cited = noteReferencesOfRow(whole, {
      ...place,
      wholeHeight: () => {
        const own = structure?.rows.find(({ id }) => id === row.id);
        const { columnWidthsPt, cellSpacingPt } = structure!;
        return own && measureRowHeight(own, columnWidthsPt, 0, 0, deps, cellSpacingPt);
      },
      pageHeight: pageBottom,
      compatibilityMode,
      ownMarks,
      rowsEnd: { at: limit.bottom, repeats },
    });
    const leaves = (all: readonly RowReference[]): RowLimit | null => {
      const last = all.find(({ references, place: at }) => notes.admit(references, at) === 'move');
      if (!last) return null;
      return last.endsAt === undefined
        ? { ...limit, endsBefore: row.id }
        : { ...limit, bottom: last.endsAt };
    };
    // The lines of all cells ask from the top down, so that a line far down in one cell does not
    // take the room of a higher one beside it. The notes then stand in the order of the text.
    const fromTop = [...cited].sort((one, other) => one.place.bottom - other.place.bottom);
    if (fromTop.some((reference, at) => reference !== cited[at])) {
      const mark = notes.mark();
      const limited = leaves(fromTop);
      if (limited) return limited;
      notes.reset(mark);
    }
    const limited = leaves(cited);
    if (limited) return limited;
    const { bottom } = notes;
    if (row.box.y + row.box.height > bottom + SAME_HEIGHT && bottom < limit.bottom - SAME_HEIGHT)
      return { ...limit, bottom };
  }
  return null;
}

/** Tells the line ids of a header row on one page from those on another. */
const nameOf = (from: FlowPlace | null): string =>
  from?.row ? JSON.stringify([from.row.row, from.row.cells]) : '';

/**
 * The table, ready to fill the page that starts at `from`. Inside a merge it places the pages
 * since the merge began first. That costs those pages, once: the pages after it go on with the
 * run. A page that is filled alone, after an edit, costs them again.
 */
function openedAt(
  content: TableContent,
  from: FlowPlace | null,
  room: Pick<TableRunRoom, 'x' | 'column' | keyof TableFrames>,
  told: number = Infinity
): TablePages {
  const { x, column, frames, verticalFrames } = room;
  const row = from?.row;
  const since = row?.carried?.since;
  const first = since ? since.from : row;
  const pages = tablePages(content, first ? startOf(content, first) : null);
  for (const [at, { sentOn, endsBefore, beside, ...place }] of (since?.pages ?? []).entries()) {
    content.among?.(beside?.zones ?? []);
    const run = pages.page(
      {
        ...{ ...place, x, column, ...(beside && { x: beside.x, column: beside.column }) },
        ...(frames && verticalFrames ? { frames, verticalFrames } : {}),
        pageHoldsContent: at === 0 && since!.pageHoldsContent,
        following: () => null,
        ...(sentOn || at === told ? { endsBefore } : {}),
      },
      ''
    );
    // The rows end the page by their own rules, which is what the next page reads. Only an end
    // that the content below the table asked for has to be told.
    if (endsBefore && at !== told && !opens(run, endsBefore))
      return openedAt(content, from, room, at);
  }
  content.among?.(null);
  return pages;
}

const nestedRowsOf =
  ({ deps, widthPt }: TableContent): NestedRows =>
  (table) =>
    // Which rows there are does not depend on the width or on the depth.
    readTableStructure(
      table,
      widthPt,
      1,
      deps.styleCascade,
      deps.displayMode,
      deps.revisionAuthorFilter,
      deps.compatibilityMode
    )?.rows ?? [];

function startOf(
  content: TableContent,
  { row, cells, carried }: NonNullable<FlowPlace['row']>
): TableRunStart | null {
  const { structure } = content;
  const rowIndex = structure?.rows.findIndex(({ id }) => id === row) ?? -1;
  if (!structure || !carried || rowIndex < 0) return null;
  const headerGroupDegraded = ordinary(carried.headers);
  const headers = headerGroupDegraded ? 0 : leadingHeaderRows(structure).length;
  return {
    bodyRowIndex: rowIndex - headers,
    fragmentIndex: carried.unbroken ? 0 : 1,
    repeat: carried.repeat,
    repeatsEnabled: carried.repeats,
    headerGroupDegraded,
    start: carried.headers,
    // A row that goes on is taller than the room it left, in every mode that does not ask.
    naturalHeight: carried.moved?.natural ?? Infinity,
    baselineBodyHeight: carried.moved?.baseline ?? Infinity,
    ...(cells.length > 0
      ? { cursors: rowCursors(structure.rows[rowIndex]!, cells, nestedRowsOf(content)) }
      : {}),
  };
}

const holdsMerge = (row: SemanticTableRow): boolean =>
  row.cells.some((cell) => cell.vMergeContinue || cell.headsVerticalMerge === true);

const rowsBeside = ({ deps, column }: TableBeside, x: number): RowsBeside => ({
  ...{ zones: deps.pageExclusionZones?.() ?? [], x, column },
});

function rowPlace(
  content: TableContent,
  next: TablePageOpening,
  from: FlowPlace | null,
  placed: TableFragmentRecord | null,
  { x, y, bottom, pageBottom, pageHoldsContent, endsBefore, beside }: TableRoom & RowLimit,
  rules: FlowRules
): NonNullable<FlowPlace['row']> {
  const { row, cursors } = next;
  const cells = cursors ? rowPlaces(row, cursors, nestedRowsOf(content)) : [];
  let since: TableSince | null = null;
  if (!next.plain || holdsMerge(row)) {
    const before = from?.row?.carried?.since ?? {
      from: from?.row ?? null,
      pageHoldsContent,
      pages: [],
    };
    const page = {
      ...{ y, bottom },
      ...(bottom === pageBottom ? {} : { pageBottom }),
      ...(cursors ? {} : { endsBefore: row.id }),
      ...(endsBefore === row.id && !cursors ? { sentOn: true as const } : {}),
      ...(beside ? { beside: rowsBeside(beside, x + content.insetPt) } : {}),
    };
    since = { ...before, pages: [...before.pages, page] };
  }
  const isUnbroken = !placed && (!from?.row || from.row.carried?.unbroken === true);
  const carried = carriedOf(next, since, rules);
  const unbroken = isUnbroken ? { unbroken: true as const } : {};
  return { row: row.id, cells, carried: { ...carried, ...unbroken } };
}

function carriedOf(
  next: TablePageOpening,
  since: TableSince | null,
  { compatibilityMode }: FlowRules
): TableCarry {
  // Before mode 15 the repeat above a row that goes on depends on the height of the whole row.
  const readsHeight =
    !next.cursors || hasCompatibilityRule(compatibilityMode, 'repeatKeepsWholeRow');
  return {
    repeats: next.repeatsEnabled,
    repeat: next.repeat,
    // The later pages only ask whether the rows are ordinary, and whether each keeps whole.
    headers:
      next.start === 'whole-rows' ? 'whole-rows' : next.headerGroupDegraded ? 'ordinary' : 'atomic',
    moved: readsHeight ? { natural: next.naturalHeight, baseline: next.baselineBodyHeight } : null,
    since,
  };
}

function placedOf(
  block: string,
  from: FlowPlace | null,
  { fragment, y, next, wraps, newPage }: TableRun,
  end: FlowPlace | null,
  positioned: PositionedRun | null = null
): TablePlaced {
  const wrap = wraps || (fragment && isOutOfFlowFragment(fragment)) ? positioned?.wrap : null;
  return {
    part: fragment && {
      from: from ?? { block, offset: 0 },
      to: end,
      spaceBefore: 0,
      opensWith: null,
      ruleRoom: 0,
      closesWithRule: false,
      rows: wrap ? { ...fragment, floatingWrap: wrap } : fragment,
    },
    y,
    end,
    endsPage: false,
    moved: next !== null && fragment === null,
    ...(newPage ? { newPage } : {}),
  };
}
