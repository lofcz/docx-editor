// How far each list has counted at a place in a story.
//
// A list item's number is the count of items of its level since the last item of a shallower
// level (`w:lvlRestart`, ECMA-376 Part 1, 17.9.10: without it a level restarts after any
// shallower one). Counting that from the start of the story reads every item before it. These
// counts can be joined: the counts of a run of blocks and of the run after it give the counts
// of both, so a sequence can keep them per node and a prefix read gives the number.
//
// A long document can have thousands of lists, and the upper nodes of a story hold all of
// them. So the counts are a tree over the list numbers, shared between versions: a join takes
// every part that only one side has as it is, and remembers the parts it made. After an edit
// it makes only the parts on the way to the lists that the edit changed.

/** One level of one list over a run of blocks. */
export interface LevelCount {
  /** Items of this level since the last shallower item in the run, or since its start. */
  readonly count: number;
  /** The run holds a shallower item, so counts from before the run do not carry on. */
  readonly restarted: boolean;
}

/** The nine levels of one list. */
export type ListLevels = readonly LevelCount[];

/** The counts of all lists with an item in a run, by list number. */
export interface ListCounts {
  /** 0: a slot holds the levels of one list. Otherwise it holds counts of the height below. */
  readonly height: number;
  /** Which of the 32 slots are used, as bits. `slots` holds only those, in order. */
  readonly used: number;
  readonly slots: readonly (ListCounts | ListLevels)[];
}

const BITS = 5;
const WIDTH = 1 << BITS;
/** `w:ilvl` is 0 to 8 (ECMA-376 Part 1, 17.9.3). */
const LEVELS = 9;
/** Seven slots deep reaches every 32-bit list number. */
const MAX_HEIGHT = 6;

export const NO_LISTS: ListCounts = Object.freeze({ height: 0, used: 0, slots: [] });

const UNTOUCHED: LevelCount = Object.freeze({ count: 0, restarted: false });
const RESTARTED: LevelCount = Object.freeze({ count: 0, restarted: true });
const ONE: LevelCount = Object.freeze({ count: 1, restarted: false });

/** The levels that one item leaves, by the level of the item. */
const ITEM_LEVELS: readonly ListLevels[] = Array.from({ length: LEVELS }, (_, own) =>
  Array.from({ length: LEVELS }, (__, at) => (at < own ? UNTOUCHED : at === own ? ONE : RESTARTED))
);

/**
 * One value per list and level, so that a list item that was only typed in has the counts it
 * had, and the joins above it are known.
 */
const items = new Map<number, ListCounts>();
/** Without a bound a hostile file could grow this; an entry that is gone costs a few joins. */
const MAX_ITEMS = 50_000;

/**
 * The counts of one list item. `list` is a whole number from 0; readers number their lists
 * without large gaps.
 */
export function listItemCounts(list: number, level: number): ListCounts {
  if (!Number.isInteger(list) || list < 0 || list > 0x7fffffff)
    throw new RangeError(`Not a list number: ${list}.`);
  const own = Math.min(LEVELS - 1, Math.max(0, Math.trunc(level) || 0));
  const key = list * LEVELS + own;
  const known = items.get(key);
  if (known) return known;
  let counts: ListCounts = single(0, list % WIDTH, ITEM_LEVELS[own]!);
  for (let rest = Math.floor(list / WIDTH); rest > 0; rest = Math.floor(rest / WIDTH))
    counts = single(counts.height + 1, rest % WIDTH, counts);
  if (items.size >= MAX_ITEMS) items.clear();
  items.set(key, counts);
  return counts;
}

/** The levels of one list, or undefined when the run holds no item of it. */
export function levelsOf(counts: ListCounts, list: number): ListLevels | undefined {
  if (Math.floor(list / WIDTH ** (counts.height + 1)) > 0) return undefined;
  let node = counts;
  for (;;) {
    const slot = Math.floor(list / WIDTH ** node.height) % WIDTH;
    if (!(node.used & (1 << slot))) return undefined;
    const value = node.slots[bitCount(node.used & ((1 << slot) - 1))]!;
    if (node.height === 0) return value as ListLevels;
    node = value as ListCounts;
  }
}

/** The counts of a run followed by another. */
export function joinListCounts(left: ListCounts, right: ListCounts): ListCounts {
  if (right.used === 0) return left;
  if (left.used === 0) return right;
  const height = Math.max(left.height, right.height);
  return join(raised(left, height), raised(right, height));
}

let made = 0;
/** Slots written by joins since the module loaded: the cost that tests hold. @internal */
export const joinedListSlots = (): number => made;

/** Joins by their two halves. The halves are shared between versions, so the joins are too. */
const joined = new WeakMap<ListCounts, WeakMap<ListCounts, ListCounts>>();

function join(left: ListCounts, right: ListCounts): ListCounts {
  let known = joined.get(left);
  if (!known) joined.set(left, (known = new WeakMap()));
  const before = known.get(right);
  if (before) return before;
  const slots: (ListCounts | ListLevels)[] = [];
  let fromLeft = 0;
  let fromRight = 0;
  for (let slot = 0; slot < WIDTH; slot += 1) {
    const bit = 1 << slot;
    const a = left.used & bit ? left.slots[fromLeft++]! : null;
    const b = right.used & bit ? right.slots[fromRight++]! : null;
    if (a && b)
      slots.push(
        left.height === 0
          ? joinLevels(a as ListLevels, b as ListLevels)
          : join(a as ListCounts, b as ListCounts)
      );
    else if (a ?? b) slots.push((a ?? b)!);
  }
  made += slots.length;
  const both = { height: left.height, used: left.used | right.used, slots };
  known.set(right, both);
  return both;
}

function joinLevels(earlier: ListLevels, later: ListLevels): ListLevels {
  return later.map((level, at) =>
    level.restarted
      ? level
      : { count: earlier[at]!.count + level.count, restarted: earlier[at]!.restarted }
  );
}

const raises = new WeakMap<ListCounts, ListCounts>();

/** The same counts with more slots above, for a join with counts of higher list numbers. */
function raised(counts: ListCounts, height: number): ListCounts {
  let node = counts;
  while (node.height < Math.min(height, MAX_HEIGHT)) {
    let above = raises.get(node);
    if (!above) raises.set(node, (above = single(node.height + 1, 0, node)));
    node = above;
  }
  return node;
}

const single = (height: number, slot: number, value: ListCounts | ListLevels): ListCounts => ({
  height,
  used: 1 << slot,
  slots: [value],
});

function bitCount(bits: number): number {
  let value = bits - ((bits >>> 1) & 0x55555555);
  value = (value & 0x33333333) + ((value >>> 2) & 0x33333333);
  return Math.imul((value + (value >>> 4)) & 0x0f0f0f0f, 0x01010101) >>> 24;
}
