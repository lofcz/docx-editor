// The run of blocks that differs between two versions of a list.
//
// Blocks are immutable and an edit shares every block that it does not touch, so a version is the
// one before it with one run replaced. A reader that keeps something for each block, or a count
// over them, reads the blocks of that run and keeps the rest.
//
// Finding the run costs the length of the lists, and a pass has many readers of the same two
// versions. So the run is kept with the later version: the one that made it from the earlier one
// ({@link withRun}) names the run, and otherwise the first reader finds it.

import { weakRefOf, type WeakRefOf } from '../store/package/weak-ref.ts';

/** `[from, before)` of the earlier list became `[from, after)`. */
export interface BlockRun {
  readonly from: number;
  readonly before: number;
  readonly after: number;
}

type List = readonly unknown[];

/**
 * The run from one earlier version, by the later one. The earlier one is not kept alive. A list
 * that a reader compared does not change any more.
 */
const known = new WeakMap<List, { readonly before: WeakRefOf<List>; readonly run: BlockRun }>();
/** Shorter lists are compared: that costs less than a record. */
const MIN_KEPT = 64;

const keep = (before: List, after: List, run: BlockRun): void => {
  if (after.length >= MIN_KEPT) known.set(after, { before: weakRefOf(before), run });
};

/** Tell the readers of `after` which run of `before` an edit replaced. */
export function noteRun(before: List, after: List, run: BlockRun): void {
  keep(before, after, shortestRun(before, after, run));
}

/** `run`, which holds every difference, without the blocks at its ends that both lists hold. */
export function shortestRun(before: List, after: List, run: BlockRun): BlockRun {
  let { from, before: last, after: next } = run;
  while (from < last && from < next && before[from] === after[from]) from += 1;
  while (last > from && next > from && before[last - 1] === after[next - 1]) {
    last -= 1;
    next -= 1;
  }
  const end = after.length;
  const isEmpty = from === last && from === next;
  return isEmpty ? { from: end, before: end, after: end } : { from, before: last, after: next };
}

/** The run of two changes in a row: `first` made the list that `second` changed. */
export function joinRuns(first: BlockRun, second: BlockRun): BlockRun {
  if (first.from === first.before && first.from === first.after) return second;
  if (second.from === second.before && second.from === second.after) return first;
  const end = Math.max(first.after, second.before);
  return {
    from: Math.min(first.from, second.from),
    before: first.before + end - first.after,
    after: second.after + end - second.before,
  };
}

/** The shortest run that holds every difference. It is empty for lists with the same blocks. */
export function changedRun<Block>(
  before: readonly Block[],
  after: readonly Block[],
  /** Whether a block that both lists hold is still the same to the reader. */
  stays?: (block: Block) => boolean
): BlockRun {
  if (stays) return comparedRun(before, after, stays);
  const end = after.length;
  if (before === after) return { from: end, before: end, after: end };
  const noted = known.get(after);
  if (noted?.before.deref() === before) return noted.run;
  const run = comparedRun(before, after);
  keep(before, after, run);
  return run;
}

/** {@link changedRun} from a version that is not the last one: what is kept stays that of the last. */
export function comparedRun<Block>(
  before: readonly Block[],
  after: readonly Block[],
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
export function spliced<Item>(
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

/** The next version of `list`, as {@link spliced} makes it. The run is known to its readers. */
export function withRun<Item>(
  list: readonly Item[],
  from: number,
  before: number,
  now: readonly Item[]
): Item[] {
  const next = spliced(list, from, before, now);
  keep(list, next, shortestRun(list, next, { from, before, after: from + now.length }));
  return next;
}
