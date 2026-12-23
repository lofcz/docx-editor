// What a table keeps from the pages it stood on.
//
// A page of a table follows from its start, its room and the rows it reads. So the same question
// has the same answer, and an edit in a cell leaves the answers that did not read its row.

import { sameData, sameFlowPlace, type FlowPlace } from '../flow/flow-token.ts';
import type { TableFragmentRecord } from '../semantic-records.ts';
import type { SemanticTableRow, SemanticTableStructure } from '../semantic-table.ts';
import type { TableFlowDeps } from '../table-flow-deps.ts';
import { leadingHeaderRows } from '../table-header-group-start.ts';
import { changedRows, type ChangedRows } from '../table-row-changes.ts';
import { partWithCellText } from '../table-paragraph-update.ts';
import { TableRowBoxes } from './table-row-boxes.ts';
import type { TableRun, TableRunRoom } from './table-run.ts';

interface KeptRun {
  readonly from: FlowPlace | null;
  readonly room: Omit<TableRunRoom, 'following'>;
  /** What the rows asked of the content below the table, and what it answered. */
  readonly asked: readonly (readonly [height: number, opening: number | null | undefined])[];
  /** The first row that the page read. The last one is in the run. */
  readonly first: number;
  readonly run: TableRun;
}

/** Notes seldom ask twice. More answers than this for one start are of notes that were edited. */
const MOST_ANSWERS = 8;

/** The parts of a table with other text in one cell, whose lines stand as before. */
export interface CellText {
  /** The rows with the old text, and the row that has the new one. */
  readonly before: SemanticTableStructure;
  readonly row: string;
  /** Each part that shows the row, by the same part with the old text. */
  readonly parts: ReadonlyMap<TableFragmentRecord, TableFragmentRecord>;
}

export interface TableMemory {
  /** Set when nothing but the text of one cell differs from the table before. */
  readonly text?: CellText;
  readonly rowBoxes: TableRowBoxes;
  /**
   * The last pages from each start, by the name of the start. A page with notes asks for its rows
   * again with less room for them, so it has one for each time.
   */
  readonly runs: Map<string, readonly KeptRun[]>;
}

export const emptyMemory = (): TableMemory => ({ rowBoxes: new TableRowBoxes(), runs: new Map() });

/**
 * The memory of the table `before` for the same table with other rows. `showsSame` tells whether a
 * row shows the same of the rest of the document as before.
 */
export function memoryAfter(
  before: SemanticTableStructure,
  { rowBoxes: known, runs }: TableMemory,
  after: SemanticTableStructure,
  deps: TableFlowDeps,
  showsSame: (row: SemanticTableRow) => boolean = () => true
): TableMemory {
  const others = after.rows.flatMap((row, at) => (showsSame(row) ? [] : [at]));
  const rowBoxes = others.length ? known.without(others.map((at) => after.rows[at]!.id)) : known;
  const changed = together(changedRows(before, after), others);
  if (!changed) return { rowBoxes, runs };
  if (before.rows.length > after.rows.length)
    rowBoxes.keepOnly(new Set(after.rows.map(({ id }) => id)));
  // The header rows repeat on every page, those of the table before on the pages kept from it.
  const headers = Math.max(leadingHeaderRows(before).length, leadingHeaderRows(after).length);
  const stays = ({ first, run }: KeptRun): boolean =>
    run.through < changed.first || (first - 1 > changed.last && headers <= changed.first);
  const kept = new Map<string, readonly KeptRun[]>();
  for (const [name, all] of runs) {
    const left = all.filter(stays);
    if (left.length) kept.set(name, left);
  }
  const [previous, row] = [before.rows[changed.first], after.rows[changed.last]];
  if (others.length || changed.first !== changed.last || !previous || !row)
    return { rowBoxes, runs: kept };
  // The text of one cell. Where its lines stay, the pages stay too.
  const parts = new Map<TableFragmentRecord, TableFragmentRecord>();
  const same = new Map(runs);
  for (const [name, all] of runs) {
    const mine: KeptRun[] = [];
    for (const one of all) {
      if (stays(one)) {
        mine.push(one);
        continue;
      }
      const { fragment, next } = one.run;
      const text = { structure: after, previous, row };
      const part = fragment && partWithCellText(fragment, text, deps);
      if (fragment && !part) return { rowBoxes, runs: kept };
      if (fragment && part && part !== fragment) parts.set(fragment, part);
      const opens = next !== null && next !== 'table' && next.row.id === row.id;
      const run = { ...one.run, fragment: part, next: opens ? { ...next, row } : next };
      mine.push({ ...one, run });
    }
    same.set(name, mine);
  }
  // No part shows the row, so nothing tells that its lines are as they were.
  if (parts.size === 0) return { rowBoxes, runs: kept };
  return { rowBoxes, runs: same, text: { before, row: row.id, parts } };
}

/** The changed rows and the `others`, in order, as one run of rows. */
function together(changed: ChangedRows | null, others: readonly number[]): ChangedRows | null {
  if (!others.length) return changed;
  const [first, last] = [others[0]!, others.at(-1)!];
  return changed
    ? { first: Math.min(changed.first, first), last: Math.max(changed.last, last) }
    : { first, last };
}

/** What the notes of a page take from its rows. */
const LIMIT = ['bottom', 'endsBefore'] as const;
const PLACE = ['x', 'y', 'pageBottom', 'pageHoldsContent', 'mayBreak', 'stackTop'] as const;
/** What a positioned table measures from. */
const FRAMES = ['frames', 'verticalFrames'] as const;

/** The same place on the page, whatever its notes take. */
const samePlace = (kept: KeptRun, from: FlowPlace | null, room: KeptRun['room']): boolean =>
  PLACE.every((key) => kept.room[key] === room[key]) &&
  FRAMES.every((key) => sameData(kept.room[key], room[key])) &&
  sameFlowPlace(kept.from, from);

const sameLimit = (kept: KeptRun, room: KeptRun['room']): boolean =>
  LIMIT.every((key) => kept.room[key] === room[key]);

/** The page from `from` where the table stood in the same room, or null. */
export function keptRun(
  { runs }: TableMemory,
  name: string,
  from: FlowPlace | null,
  room: TableRunRoom
): TableRun | null {
  const kept = runs.get(name)?.find((one) => sameLimit(one, room) && samePlace(one, from, room));
  return kept?.asked.every(([height, opening]) => Object.is(room.following(height), opening))
    ? kept.run
    : null;
}

/** Fills a page with `fill` and keeps the answer. */
export function keepRun(
  { runs }: TableMemory,
  name: string,
  from: FlowPlace | null,
  room: TableRunRoom,
  first: number,
  fill: (room: TableRunRoom) => TableRun
): TableRun {
  const asked: [number, number | null | undefined][] = [];
  const run = fill({
    ...room,
    following: (height) => {
      const opening = room.following(height);
      asked.push([height, opening]);
      return opening;
    },
  });
  const { x, y, bottom, pageBottom, pageHoldsContent, endsBefore, mayBreak, stackTop } = room;
  const { frames, verticalFrames } = room;
  const place = {
    ...{ x, y, bottom, pageBottom, pageHoldsContent, endsBefore, mayBreak, stackTop },
    ...(frames && verticalFrames ? { frames, verticalFrames } : {}),
  };
  const others = (runs.get(name) ?? []).filter(
    (one) => samePlace(one, from, place) && !sameLimit(one, place)
  );
  runs.set(name, [{ from, room: place, asked, first, run }, ...others.slice(0, MOST_ANSWERS - 1)]);
  return run;
}
