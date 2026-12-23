// Columns that end at one height, before a section that goes on on the same sheet
// (`w:cols`, CT_Columns, ECMA-376 Part 1, 17.6.4).
//
// The region is one unit of the page. The search looks for the lowest height at which the text
// of the section still ends in the region. Its interval only gets smaller, so it ends.

import { LINE_FLAGS, type LineProfile } from '../../../boxes/block-box.ts';
import type { PlacedBox } from '../../page-filler.ts';
import { paragraphOf, type BlockReader } from '../block-reader.ts';
import { lineAt, lineCount } from '../line-runs.ts';
import type { PageRoom } from '../page-parts.ts';
import type { ColumnsFill, RunColumns } from './regions.ts';

/** The search stops once the height is known this tightly, in points. */
const TOLERANCE_PT = 0.25;
const MAX_STEPS = 20;

export function balancedColumns(
  run: RunColumns,
  {
    top,
    bottom,
    columns,
    room,
    reader,
  }: {
    readonly top: number;
    readonly bottom: number;
    readonly columns: number;
    readonly room: PageRoom;
    readonly reader: BlockReader;
  }
): ColumnsFill {
  const mark = room.notes?.mark();
  const floats = room.floats?.mark();
  /** Tables that stay where they stand in the columns before they balance. */
  let kept: ReadonlyMap<string, number> | undefined;
  const again = (limit: number): ColumnsFill => {
    const fill = (): ColumnsFill => {
      room.notes?.reset(mark);
      return run(Math.min(limit, bottom));
    };
    room.floats?.reset(floats);
    return room.floats ? room.floats.settled(fill, kept) : fill();
  };
  const natural = again(bottom);
  // A section that goes on on another page fills this one to its end.
  if (natural.why !== 'section') return natural;
  kept = room.floats?.keptPlaces;
  const total = natural.bottoms.reduce((sum, end) => sum + Math.max(0, end - top), 0);
  if (total <= 0) return natural;
  let low = Math.max(top + total / columns, lowestColumnBreak(natural.placed, reader, top));
  let high = Math.max(...natural.bottoms) + 0.01;
  for (let step = 0; step < MAX_STEPS && high - low > TOLERANCE_PT; step += 1) {
    const middle = (low + high) / 2;
    const trial = again(middle);
    // Notes ask for the whole page again.
    if (trial.why === 'refill') return trial;
    if (trial.why === 'section') high = middle;
    else low = middle;
  }
  // The page keeps the notes of the last run, so that run is the result. Where no height below
  // the natural one holds the text, the columns stay as they were.
  const result = again(high);
  return result.why === 'section' || result.why === 'refill' ? result : again(bottom);
}

const blockOf = (reader: BlockReader, { block }: PlacedBox) => {
  reader.goTo(block);
  return reader.peek(1);
};

/**
 * The lowest line that an authored column break ends (`w:br`, CT_Br, 17.3.3.1). A shorter region
 * would push that line over its end before the break applies.
 */
function lowestColumnBreak(placed: readonly PlacedBox[], reader: BlockReader, top: number): number {
  let lowest = top;
  for (const part of placed) {
    const paragraph = paragraphOf(blockOf(reader, part));
    if (!paragraph) continue;
    lowest = Math.max(lowest, breakIn(part.beside?.lines ?? paragraph.lines, part));
  }
  return lowest;
}

function breakIn(
  lines: LineProfile,
  { y, spaceBefore, ruleRoom, from, to, beside }: PlacedBox
): number {
  const first = beside ? from : null;
  const end = to ? lineAt(lines, to, first) : lineCount(lines);
  let bottom = y + spaceBefore + ruleRoom;
  let lowest = 0;
  for (let line = lineAt(lines, from, first); line < end; line += 1) {
    bottom += lines.heights[line]!;
    if (lines.flags[line]! & LINE_FLAGS.columnBreakAfter) lowest = bottom;
  }
  return lowest;
}
