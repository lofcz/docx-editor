// Where a table ends on a page, for the text run.
//
// The row rules are those of the table paginator, which runs for this page alone
// (`boxes/table-run.ts`). A table that fits as a whole takes no run: its height says so.

import { hasCompatibilityRule } from '../../compatibility/compatibility-rules.ts';
import type { BoxPart, TableProfile } from '../../boxes/block-box.ts';
import { tableContentOf, type TableContent } from '../../boxes/table-boxes.ts';
import {
  runTableOnPage,
  type TableRun,
  type TableRunRoom,
  type TableRunStart,
} from '../../boxes/table-run.ts';
import type { TableFragmentRecord } from '../../semantic-records.ts';
import { readTableStructure } from '../../semantic-table.ts';
import { shiftBlocks } from '../../table-fragment-finalize.ts';
import type { TablePageOpening } from '../../table-flow-cursor.ts';
import { leadingHeaderRows, type HeaderGroupStart } from '../../table-header-group-start.ts';
import { tableKeepOpening } from '../../table-row-keeps.ts';
import type { FlowPlace, TableCarry } from '../flow-token.ts';
import type { FlowRules } from './flow-rules.ts';
import type { TablePlaced, TableRoom, TableRules } from './table-parts.ts';
import { rowCursors, rowPlaces, type NestedRows } from './table-places.ts';

/** Header rows that a page break moves into the body's rows (`headerGroupStart`). */
const ordinary = (start: HeaderGroupStart): boolean =>
  start === 'ordinary' || start === 'ordinary-next-page' || start === 'whole-rows';

export const tableRules = (rules: FlowRules): TableRules => ({
  fill: (block, profile, from, room) => {
    const content = tableContentOf(profile);
    const run = wholeAt(content, from, room) ?? runFrom(content, from, room, 0);
    return placedOf(block.id, content, from, run, rules);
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
  // The filler has decided which rows stay, so the content below the table is not asked again.
  const room = { ...place, following: () => null, endsBefore: opensNext(to) };
  const whole = x === 0 && !to ? wholeAt(content, from, room)?.fragment : null;
  if (!whole) return runFrom(content, from, room, x).fragment;
  return shiftBlocks([whole], room.y)[0] as TableFragmentRecord;
}

/** The row that starts on the next page, or undefined when the next page goes on in a row. */
const opensNext = (to: FlowPlace | null): string | undefined =>
  to?.row && to.row.cells.length === 0 ? to.row.row : undefined;

/** The whole table where it fits, with its records at the top of a page. */
function wholeAt(
  { whole }: TableContent,
  from: FlowPlace | null,
  { y, bottom }: Pick<TableRoom, 'y' | 'bottom'>
): TableRun | null {
  return !from?.row && whole && y + whole.y <= bottom ? { ...whole, y: y + whole.y } : null;
}

const runFrom = (
  content: TableContent,
  from: FlowPlace | null,
  room: Omit<TableRunRoom, 'x'>,
  x: number
): TableRun => {
  const row = from?.row;
  const start = row ? startOf(content, row) : null;
  const part = row ? JSON.stringify([row.row, row.cells]) : '';
  return runTableOnPage(content, start, { ...room, x }, part);
};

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

function carriedOf(next: TablePageOpening, { compatibilityMode }: FlowRules): TableCarry {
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
    spans: [],
  };
}

function placedOf(
  block: string,
  content: TableContent,
  from: FlowPlace | null,
  { fragment, y, next }: TableRun,
  rules: FlowRules
): TablePlaced {
  const start: FlowPlace = { block, offset: 0 };
  let end: FlowPlace | null = null;
  if (next === 'table') end = start;
  else if (next) {
    if (!next.plain) throw new Error('A merge over a page line');
    const { row, cursors } = next;
    const cells = cursors ? rowPlaces(row, cursors, nestedRowsOf(content)) : [];
    end = { ...start, row: { row: row.id, cells, carried: carriedOf(next, rules) } };
  }
  return {
    part: fragment && {
      from: from ?? start,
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
