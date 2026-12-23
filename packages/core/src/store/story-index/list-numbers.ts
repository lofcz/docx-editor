// The counters of a list item, read from the sums of the story.
//
// A read costs the depth of the place: one prefix, and for each level that a `w:startOverride`
// restarted before it, the run from the nearest such restart. It passes no other restart, so
// ten and a thousand of them cost the same.

import {
  changedRestarts,
  effectOf,
  holdsRestart,
  LIST_LEVELS,
  restartedNums,
  type ListCounters,
  type ListItem,
} from './list-state.ts';
import { joinFacts, type StoryFacts } from './story-facts.ts';
import type { StoryIndex } from './story-index.ts';
import { factsBefore, factsBetween, findPlace, type StoryPlace } from './story-places.ts';

/** Reads the counters of one story, version after version. */
export class ListNumbers {
  private story: StoryIndex | null = null;
  /**
   * The `w:num` that restart a level, by list and level, in the order of their first item on an
   * overridden level. The order of the restarts is the order of these items in the story.
   */
  private readonly restarts = new Map<string, number[]>();
  private readonly keyOf = new Map<number, string>();

  constructor(private readonly itemOf: (place: StoryPlace) => ListItem | null) {}

  /**
   * Follow the story to `next`. `touched` names the `w:num` with a restarting item among the
   * changed paragraphs of both versions; without it every `w:num` is found again.
   */
  follow(next: StoryIndex, touched?: ReadonlySet<number>): void {
    const before = this.story;
    this.story = next;
    const restarts = next.blocks.summary.listRestarts;
    if (!touched || !before) {
      this.restarts.clear();
      this.keyOf.clear();
      for (const num of restartedNums(restarts)) this.place(next, num);
      return;
    }
    // A row can gain or lose items without a change of its own, when the row above it changed.
    const moved = new Set(touched);
    for (const num of changedRestarts(before.blocks.summary.listRestarts, restarts)) moved.add(num);
    // Take all of them out first: the order of the others stays, and a place is found by it.
    for (const num of moved) this.remove(num);
    for (const num of moved) this.place(next, num);
  }

  /** The counters at `place`, with its own item counted. */
  at(place: StoryPlace, item: ListItem): ListCounters {
    return this.through(item.list, place);
  }

  /** The counters of a list after everything up to a place, its block included. */
  through(list: number, place: StoryPlace): ListCounters {
    const story = this.story!;
    const through = joinFacts(factsBefore(place), place.block.facts);
    const whole = effectOf(through.lists, list);
    return Array.from({ length: LIST_LEVELS }, (_, level) => {
      const num = this.nearestRestart(list, level, through);
      if (num === null) return whole?.[level]?.value ?? null;
      const from = findPlace(story, (facts) => holdsRestart(facts.listRestarts, num))!;
      return effectOf(factsBetween(from, place).lists, list)?.[level]?.value ?? null;
    });
  }

  /** The list in which a `w:num` restarts a level; undefined for one that restarts none. */
  listOf(num: number): number | undefined {
    const key = this.keyOf.get(num);
    return key === undefined ? undefined : Number(key.slice(0, key.indexOf(':')));
  }

  /** The `w:num` whose restart of a level is the last one up to a place, by the sums up to it. */
  private nearestRestart(list: number, level: number, through: StoryFacts): number | null {
    const nums = this.restarts.get(`${list}:${level}`);
    if (!nums) return null;
    const passed = countPassed(nums, through);
    return passed > 0 ? nums[passed - 1]! : null;
  }

  private remove(num: number): void {
    const key = this.keyOf.get(num);
    if (key === undefined) return;
    const nums = this.restarts.get(key)!;
    nums.splice(nums.indexOf(num), 1);
    this.keyOf.delete(num);
  }

  private place(story: StoryIndex, num: number): void {
    const first = findPlace(story, (facts) => holdsRestart(facts.listRestarts, num));
    const item = first && this.itemOf(first);
    if (!item) return;
    const key = `${item.list}:${item.level}`;
    const nums = this.restarts.get(key) ?? [];
    this.restarts.set(key, nums);
    nums.splice(countPassed(nums, factsBefore(first)), 0, num);
    this.keyOf.set(num, key);
  }
}

/** How many of `nums`, in the order of their first items, have that item in a run. */
function countPassed(nums: readonly number[], run: StoryFacts): number {
  let low = 0;
  let high = nums.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (holdsRestart(run.listRestarts, nums[middle]!)) low = middle + 1;
    else high = middle;
  }
  return low;
}
