// How far each list has counted at a place in a story.
//
// Every `w:num` over one `w:abstractNum` counts together, on nine levels (ECMA-376 Part 1, 17.9).
// What an item does to a level follows from its own level and its `w:num` alone, so the effect of
// a run of blocks on each level can be joined with the effect of the run after it. A sequence
// keeps these effects per node, and a prefix read gives the counters at any place.
//
// One rule asks what came before: a `w:num` with a `w:startOverride` (17.9.27) starts a level
// again at its first item on an overridden level, and only there. The effects leave that out.
// `listRestarts` counts these items per `w:num`, which finds the first one, and a reader of a
// counter starts at the nearest such place of its level (`list-numbers.ts`).

import { NumberTrees, type NumberTree } from './number-tree.ts';

/** The nine counters at a place; null for a level that does not count. */
export type ListCounters = readonly (number | null)[];

/** What a run of blocks does to one level of one list. */
export interface LevelEffect {
  /** The run sets the level, whatever it held before. */
  readonly fixed: boolean;
  /** What the run adds to a level that counts already. */
  readonly add: number;
  /** What the level holds after the run when it did not count before. Null: still not counting. */
  readonly value: number | null;
}

/** The nine levels of one list, and after them the number of its items ({@link itemCount}). */
export type ListEffect = readonly LevelEffect[];

/** The effects of a run on every list that has an item in it, by list number. */
export type ListEffects = NumberTree<ListEffect>;

export const LIST_LEVELS = 9;

const effects = new NumberTrees<ListEffect>((left, right) =>
  right.map((next, level) => joinLevel(left[level]!, next))
);
const counts = new NumberTrees<number>((left, right) => left + right);

export const NO_LISTS: ListEffects = effects.empty;
export const NO_RESTARTS: NumberTree<number> = counts.empty;

function joinLevel(left: LevelEffect, right: LevelEffect): LevelEffect {
  if (right.fixed || (left.add === 0 && !left.fixed && left.value === null)) return right;
  if (right.add === 0 && right.value === null) return left;
  return {
    fixed: left.fixed,
    add: left.add + right.add,
    value: left.value === null ? right.value : left.value + right.add,
  };
}

/** The lists of a run with a paragraph whose list is not known. Reading them is a mistake. */
export const UNREAD_LISTS: ListEffects = Object.freeze({
  get height(): number {
    throw unread();
  },
  get used(): number {
    throw unread();
  },
  get slots(): ListEffects['slots'] {
    throw unread();
  },
});
const unread = (): Error => new Error('The lists of this story are not read yet.');

export function joinLists(left: ListEffects, right: ListEffects): ListEffects {
  if (left === UNREAD_LISTS || right === UNREAD_LISTS) return UNREAD_LISTS;
  return effects.join(left, right);
}

export const joinRestarts = (left: NumberTree<number>, right: NumberTree<number>) =>
  counts.join(left, right);

/** The effect of a run on one list; undefined when the run holds no item of it. */
export const effectOf = (lists: ListEffects, list: number): ListEffect | undefined =>
  effects.get(lists, list);

/** The items of a list in a run. */
export const itemCount = (lists: ListEffects, list: number): number =>
  effectOf(lists, list)?.[LIST_LEVELS]?.value ?? 0;

/** The effects by list number. */
export const listEffects = (lists: ListEffects): Iterable<readonly [number, ListEffect]> =>
  effects.entries(lists);

/** Whether a run holds an item that can restart `num`. */
export const holdsRestart = (restarts: NumberTree<number>, num: number): boolean =>
  (counts.get(restarts, num) ?? 0) > 0;

/** The numbers of `w:num` with an item in the run that can restart them. */
export function* restartedNums(restarts: NumberTree<number>): Generator<number, void> {
  for (const [num] of counts.entries(restarts)) yield num;
}

/** The `w:num` with another number of restarting items in the two runs. */
export const changedRestarts = (
  a: NumberTree<number>,
  b: NumberTree<number>
): Generator<number, void> => counts.differing(a, b);

/** Slots that joins of list effects wrote so far: the cost that tests hold. @internal */
export const writtenListSlots = (): number => effects.writtenSlots;

/** A paragraph as an item of a list. Items of one `w:num` and level share one object. */
export interface ListItem {
  /** Paragraphs with one list number count together. */
  readonly list: number;
  readonly level: number;
  /** The start of each level for the item's `w:num`: what a level holds that does not count. */
  readonly starts: readonly number[];
  readonly effects: ListEffects;
  /** The number of the item's `w:num` when it overrides the start of the item's level. */
  readonly restarts: number | null;
  readonly restartCounts: NumberTree<number>;
}

/** The nine counters after `item`, from those before it. `restarted`: the item starts its level again. */
export function countersAfter(
  counters: ListCounters,
  item: ListItem,
  restarted: boolean
): ListCounters {
  const effect = effectOf(item.effects, item.list)!;
  return counters.map((before, level) => {
    if (restarted && level === item.level) return item.starts[level] ?? 1;
    const { fixed, add, value } = effect[level]!;
    return fixed || before === null ? value : before + add;
  });
}

const UNTOUCHED: LevelEffect = Object.freeze({ fixed: false, add: 0, value: null });
const STOPPED: LevelEffect = Object.freeze({ fixed: true, add: 0, value: null });
const ONE_ITEM: LevelEffect = Object.freeze({ fixed: false, add: 1, value: 1 });

export function listItem(options: {
  readonly list: number;
  readonly level: number;
  readonly starts: readonly number[];
  /** Whether an item on `level` makes `deeper` start again (`w:lvlRestart`, 17.9.10). */
  readonly restartsDeeper: (deeper: number) => boolean;
  readonly restarts: number | null;
}): ListItem {
  const { list, level, starts, restartsDeeper, restarts } = options;
  const effect = Array.from({ length: LIST_LEVELS }, (_, at): LevelEffect => {
    // An item counts each level above it that has not started, once.
    if (at < level) return { fixed: false, add: 0, value: starts[at] ?? 1 };
    if (at === level) return { fixed: false, add: 1, value: starts[at] ?? 1 };
    return restartsDeeper(at) ? STOPPED : UNTOUCHED;
  });
  return {
    list,
    level,
    starts,
    effects: effects.of(list, [...effect, ONE_ITEM]),
    restarts,
    restartCounts: restarts === null ? counts.empty : counts.of(restarts, 1),
  };
}
