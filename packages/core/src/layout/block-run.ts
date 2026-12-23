// The run of blocks that differs between two versions of a list.
//
// Blocks are immutable and an edit shares every block that it does not touch, so a version is the
// one before it with one run replaced. A reader that keeps something for each block, or a count
// over them, reads the blocks of that run and keeps the rest.

/** `[from, before)` of the earlier list became `[from, after)`. */
export interface BlockRun {
  readonly from: number;
  readonly before: number;
  readonly after: number;
}

/** The shortest run that holds every difference. It is empty for lists with the same blocks. */
export function changedRun<Block>(
  before: readonly Block[],
  after: readonly Block[],
  /** Whether a block that both lists hold is still the same to the reader. */
  stays?: (block: Block) => boolean
): BlockRun {
  const least = Math.min(before.length, after.length);
  let from = 0;
  while (from < least && before[from] === after[from] && (!stays || stays(after[from]!))) from += 1;
  let [last, next] = [before.length, after.length];
  while (
    last > from &&
    next > from &&
    before[last - 1] === after[next - 1] &&
    (!stays || stays(after[next - 1]!))
  ) {
    last -= 1;
    next -= 1;
  }
  return { from, before: last, after: next };
}

/** `list` with `[from, before)` replaced by `now`. One copy, also for a list that grows. */
export function withRun<Item>(
  list: readonly Item[],
  from: number,
  before: number,
  now: readonly Item[]
): Item[] {
  // Room for all of them at once, whatever stands there.
  const next = list.concat(now.length > before - from ? now : []);
  next.copyWithin(from + now.length, before, list.length);
  for (let at = 0; at < now.length; at += 1) next[from + at] = now[at]!;
  next.length = list.length + now.length - (before - from);
  return next;
}
