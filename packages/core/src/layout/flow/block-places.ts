// Where each block of a story stands.
//
// An edit moves every block after it, so a list of places made for each version costs the whole
// story. This keeps the places of one version and says of a later one only which run of blocks
// is another.

import { changedRun, joinRuns, type BlockRun } from '../block-run.ts';
import type { FlowBlock } from './page-filler.ts';

type Blocks = readonly FlowBlock[];

/** The changed run may hold this many blocks before the places of the version are made anew. */
const MOST_CHANGED = 200;

const placesIn = (blocks: Blocks, from: number, to: number): ReadonlyMap<string, number> => {
  const places = new Map<string, number>();
  for (let at = from; at < to; at += 1) places.set(blocks[at]!.id, at);
  return places;
};

export class BlockPlaces {
  private constructor(
    private readonly blocks: Blocks,
    /** The version whose places are known, and its places. */
    private readonly base: Blocks,
    private readonly known: ReadonlyMap<string, number>,
    private readonly run: BlockRun,
    private readonly changed: ReadonlyMap<string, number>
  ) {}

  /** The places in `blocks`. `earlier` are those of any version before. */
  static of(blocks: Blocks, earlier?: BlockPlaces): BlockPlaces {
    if (earlier) {
      let run = joinRuns(earlier.run, changedRun(earlier.blocks, blocks));
      // Edits far from each other, one after the other, can leave a shorter run than theirs.
      if (run.after - run.from > MOST_CHANGED) run = changedRun(earlier.base, blocks);
      if (run.after - run.from <= MOST_CHANGED)
        return new BlockPlaces(
          blocks,
          earlier.base,
          earlier.known,
          run,
          placesIn(blocks, run.from, run.after)
        );
    }
    const end = blocks.length;
    return new BlockPlaces(
      blocks,
      blocks,
      placesIn(blocks, 0, end),
      { from: end, before: end, after: end },
      new Map()
    );
  }

  /** -1 for a block that the version does not hold. */
  positionOf(block: string): number {
    const { from, before, after } = this.run;
    const known = this.known.get(block);
    if (known !== undefined) {
      if (known < from) return known;
      if (known >= before) return known + after - before;
    }
    return this.changed.get(block) ?? -1;
  }
}
