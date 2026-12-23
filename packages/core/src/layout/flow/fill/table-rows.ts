// Where a table ends on a page, for the text run.
//
// The row rules are those of the table paginator, which runs for this page alone
// (`boxes/table-run.ts`). A table that fits as a whole takes no run: its height says so.
//
// Every page follows from its token. A run that paused at the end of the page before gives the
// same rows without opening the table again, so pages that are filled in order go on with it.

import { hasCompatibilityRule } from '../../compatibility/compatibility-rules.ts';
import type { BoxPart, TableProfile } from '../../boxes/block-box.ts';
import { tableContentOf, type TableContent } from '../../boxes/table-boxes.ts';
import {
  tablePages,
  type TablePages,
  type TableRun,
  type TableRunRoom,
  type TableRunStart,
} from '../../boxes/table-run.ts';
import type { TableFragmentRecord } from '../../semantic-records.ts';
import { readTableStructure, type SemanticTableRow } from '../../semantic-table.ts';
import { shiftBlocks } from '../../table-fragment-finalize.ts';
import type { TablePageOpening } from '../../table-flow-cursor.ts';
import { leadingHeaderRows, type HeaderGroupStart } from '../../table-header-group-start.ts';
import { tableKeepOpening } from '../../table-row-keeps.ts';
import { sameFlowPlace, type FlowPlace, type TableCarry, type TableSince } from '../flow-token.ts';
import type { FlowRules } from './flow-rules.ts';
import type { TablePlaced, TableRoom, TableRules } from './table-parts.ts';
import { rowCursors, rowPlaces, type NestedRows } from './table-places.ts';

/** Header rows that a page break moves into the body's rows (`headerGroupStart`). */
const ordinary = (start: HeaderGroupStart): boolean =>
  start === 'ordinary' || start === 'ordinary-next-page' || start === 'whole-rows';

export const tableRules = (rules: FlowRules): TableRules => ({
  fill: (block, profile, from, room) => {
    const content = tableContentOf(profile);
    const whole = wholeAt(content, from, room);
    return whole
      ? placedOf(block.id, from, whole, null)
      : filled(block.id, content, from, room, rules);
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

/** The records of a part, where the filler placed it. */
export function tableFragment(
  profile: TableProfile,
  { from, to }: BoxPart,
  place: Pick<TableRoom, 'y' | 'bottom' | 'pageHoldsContent'>,
  x = 0
): TableFragmentRecord | null {
  const content = tableContentOf(profile);
  const whole = to ? null : wholeAt(content, from, place)?.fragment;
  if (whole && x === 0) return movedTo(whole, place.y);
  const last = lastRuns.get(content);
  if (
    last &&
    x === 0 &&
    last.y === place.y &&
    last.bottom === place.bottom &&
    last.pageHoldsContent === place.pageHoldsContent &&
    sameFlowPlace(last.from, from) &&
    sameFlowPlace(last.end, to)
  )
    return last.run.fragment;
  const room = { ...place, x, following: () => null };
  const run = openedAt(content, from, x).page(room, nameOf(from));
  const endsBefore = opensNext(to);
  if (!endsBefore || opens(run, endsBefore)) return run.fragment;
  // The filler ended the page above this row for the content below the table.
  return openedAt(content, from, x).page({ ...room, endsBefore }, nameOf(from)).fragment;
}

/** The last place of a whole table: a page that is filled again mostly leaves it there. */
const moved = new WeakMap<TableFragmentRecord, TableFragmentRecord>();
function movedTo(whole: TableFragmentRecord, y: number): TableFragmentRecord {
  const known = moved.get(whole);
  if (known?.box.y === y) return known;
  const fragment = shiftBlocks([whole], y)[0] as TableFragmentRecord;
  moved.set(whole, fragment);
  return fragment;
}

/** The row that starts on the next page, or undefined when the next page goes on in a row. */
const opensNext = (to: FlowPlace | null): string | undefined =>
  to?.row && to.row.cells.length === 0 ? to.row.row : undefined;

const opens = ({ next }: TableRun, row: string): boolean =>
  next !== null && next !== 'table' && !next.cursors && next.row.id === row;

/** The whole table where it fits, with its records at the top of a page. */
function wholeAt(
  { whole }: TableContent,
  from: FlowPlace | null,
  { y, bottom }: Pick<TableRoom, 'y' | 'bottom'>
): TableRun | null {
  return !from?.row && whole && y + whole.y <= bottom ? { ...whole, y: y + whole.y } : null;
}

/** What the last page of a table left: its records, and the run that can go on below them. */
interface LastRun {
  readonly from: FlowPlace | null;
  readonly y: number;
  readonly bottom: number;
  readonly pageHoldsContent: boolean;
  readonly run: TableRun;
  readonly end: FlowPlace | null;
  /** Null when the table did not pause in a row. */
  pages: TablePages | null;
}
const lastRuns = new WeakMap<TableContent, LastRun>();

function filled(
  block: string,
  content: TableContent,
  from: FlowPlace | null,
  room: TableRoom,
  rules: FlowRules
): TablePlaced {
  const last = lastRuns.get(content);
  const goesOn = from?.row && last?.pages && sameFlowPlace(last.end, from);
  const pages = goesOn ? last.pages! : openedAt(content, from, 0);
  // A run goes on once. Another page from the same place opens the table again.
  if (last) last.pages = null;
  const run = pages.page({ ...room, x: 0 }, nameOf(from));
  const { next } = run;
  const end =
    next === null
      ? null
      : next === 'table'
        ? { block, offset: 0 }
        : { block, offset: 0, row: rowPlace(content, next, from, room, rules) };
  const { y, bottom, pageHoldsContent } = room;
  const paused = next === null || next === 'table' ? null : pages;
  lastRuns.set(content, { from, y, bottom, pageHoldsContent, run, end, pages: paused });
  return placedOf(block, from, run, end);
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
  x: number,
  told = false
): TablePages {
  const row = from?.row;
  const since = row?.carried?.since;
  const first = since ? since.from : row;
  const pages = tablePages(content, first ? startOf(content, first) : null);
  for (const [at, { y, bottom, endsBefore }] of (since?.pages ?? []).entries()) {
    const run = pages.page(
      {
        ...{ y, bottom, x },
        pageHoldsContent: at === 0 && since!.pageHoldsContent,
        following: () => null,
        ...(told ? { endsBefore } : {}),
      },
      ''
    );
    // The rows end the page by their own rules, which is what the next page reads. Only an end
    // that the content below the table asked for has to be told.
    if (!told && endsBefore && !opens(run, endsBefore)) return openedAt(content, from, x, true);
  }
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
    fragmentIndex: 1,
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

function rowPlace(
  content: TableContent,
  next: TablePageOpening,
  from: FlowPlace | null,
  { y, bottom, pageHoldsContent }: TableRoom,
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
    const page = { y, bottom, ...(cursors ? {} : { endsBefore: row.id }) };
    since = { ...before, pages: [...before.pages, page] };
  }
  return { row: row.id, cells, carried: carriedOf(next, since, rules) };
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
  { fragment, y, next }: TableRun,
  end: FlowPlace | null
): TablePlaced {
  return {
    part: fragment && {
      from: from ?? { block, offset: 0 },
      to: end,
      spaceBefore: 0,
      opensWith: null,
      ruleRoom: 0,
      closesWithRule: false,
    },
    y,
    end,
    endsPage: false,
    moved: next !== null && fragment === null,
  };
}
