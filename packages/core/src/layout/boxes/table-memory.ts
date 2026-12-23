// What a table keeps from the pages it stood on.
//
// A page of a table follows from its start, its room and the rows it reads. So the same question
// has the same answer, and an edit in a cell leaves the answers that did not read its row.

import { sameData, sameFlowPlace, type FlowPlace } from '../flow/flow-token.ts';
import type { TableFragmentRecord } from '../semantic-records.ts';
import type { SemanticTableStructure } from '../semantic-table.ts';
import type { TableFlowDeps } from '../table-flow-deps.ts';
import { leadingHeaderRows } from '../table-header-group-start.ts';
import { changedRows } from '../table-page-restart.ts';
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
  /** The last page from each start, by the name of the start. */
  readonly runs: Map<string, KeptRun>;
}

export const emptyMemory = (): TableMemory => ({ rowBoxes: new TableRowBoxes(), runs: new Map() });

/** The memory of the table `before` for the same table with other rows. */
export function memoryAfter(
  before: SemanticTableStructure,
  { rowBoxes, runs }: TableMemory,
  after: SemanticTableStructure,
  deps: TableFlowDeps
): TableMemory {
  const changed = changedRows(before, after);
  if (!changed) return { rowBoxes, runs };
  if (before.rows.length > after.rows.length)
    rowBoxes.keepOnly(new Set(after.rows.map(({ id }) => id)));
  // The header rows repeat on every page, those of the table before on the pages kept from it.
  const headers = Math.max(leadingHeaderRows(before).length, leadingHeaderRows(after).length);
  const stays = ({ first, run }: KeptRun): boolean =>
    run.through < changed.first || (first - 1 > changed.last && headers <= changed.first);
  const others = new Map([...runs].filter(([, kept]) => stays(kept)));
  const [previous, row] = [before.rows[changed.first], after.rows[changed.last]];
  if (changed.first !== changed.last || !previous || !row) return { rowBoxes, runs: others };
  // The text of one cell. Where its lines stay, the pages stay too.
  const parts = new Map<TableFragmentRecord, TableFragmentRecord>();
  const same = new Map(runs);
  for (const [name, kept] of runs) {
    if (others.has(name)) continue;
    const { fragment, next } = kept.run;
    const part = fragment && partWithCellText(fragment, { structure: after, previous, row }, deps);
    if (fragment && !part) return { rowBoxes, runs: others };
    if (fragment && part && part !== fragment) parts.set(fragment, part);
    const opens = next !== null && next !== 'table' && next.row.id === row.id;
    const run = { ...kept.run, fragment: part, next: opens ? { ...next, row } : next };
    same.set(name, { ...kept, run });
  }
  // No part shows the row, so nothing tells that its lines are as they were.
  if (parts.size === 0) return { rowBoxes, runs: others };
  return { rowBoxes, runs: same, text: { before, row: row.id, parts } };
}

const ROOM = [
  'x',
  'y',
  'bottom',
  'pageBottom',
  'pageHoldsContent',
  'endsBefore',
  'mayBreak',
  'stackTop',
] as const;
/** What a positioned table measures from. */
const FRAMES = ['frames', 'verticalFrames'] as const;

/** The page from `from` where the table stood in the same room, or null. */
export function keptRun(
  { runs }: TableMemory,
  name: string,
  from: FlowPlace | null,
  room: TableRunRoom
): TableRun | null {
  const kept = runs.get(name);
  return kept &&
    ROOM.every((key) => kept.room[key] === room[key]) &&
    FRAMES.every((key) => sameData(kept.room[key], room[key])) &&
    sameFlowPlace(kept.from, from) &&
    kept.asked.every(([height, opening]) => Object.is(room.following(height), opening))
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
  runs.set(name, { from, room: place, asked, first, run });
  return run;
}
