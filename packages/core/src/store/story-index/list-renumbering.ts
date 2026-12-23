// The list items whose numbers an edit moved, told one after the other.
//
// After Enter in a list every later item can have another number. The numbers themselves are
// read from the sums at any place, so what is on the screen is right at once. A reader that
// keeps numbers, such as the page flow, needs the others too: it takes them from here in the
// order of the list, a few at a time, and stops in between as it likes.
//
// Telling ends where the list is again what it was. From the end of the edited blocks on, the
// items of both versions are the same, so their numbers follow from two things alone: the nine
// counters, and which `w:num` have used up their restart (`list-state.ts`). When both are equal
// again, every later number is as before.

import { childSplices } from '../package/child-edits.ts';
import type { ListNumbers } from './list-numbers.ts';
import {
  countersAfter,
  holdsRestart,
  itemCount,
  listEffects,
  restartedNums,
  type ListCounters,
  type ListItem,
} from './list-state.ts';
import type { StoryFacts } from './story-facts.ts';
import type { StoryIndex } from './story-index.ts';
import { factsBefore, findPlace, type StoryPlace } from './story-places.ts';

/** A list item with the counters after it. */
export interface NumberedPlace {
  readonly place: StoryPlace;
  readonly item: ListItem;
  readonly counters: ListCounters;
}

/** What is left to tell of one list. */
interface Pending {
  /** Items of the list before the next one to tell. */
  told: number;
  /** Items before the end of the edited blocks. Those after it are the same in both versions. */
  readonly edited: number;
  /** The counters that the earlier version had there. Null when it is not known where to stop. */
  before: ListCounters | null;
  /** The `w:num` whose restart one version has used up and the other not: true for the earlier. */
  readonly spent: Map<number, boolean>;
}

/** The edited top-level blocks of a story, in both versions. */
interface EditedBlocks {
  readonly from: number;
  readonly to: number;
  readonly nextTo: number;
}

export class ListRenumbering {
  private readonly pending = new Map<number, Pending>();

  constructor(
    private story: StoryIndex,
    private readonly numbers: ListNumbers,
    private readonly itemOf: (place: StoryPlace) => ListItem | null
  ) {}

  get finished(): boolean {
    return this.pending.size === 0;
  }

  /** Take over `next`. Moves the numbers along, with the `w:num` that `restarts` names. */
  follow(next: StoryIndex, restarts: ReadonlySet<number>): void {
    const earlier = this.story;
    const edited = editedBlocks(earlier, next);
    this.story = next;
    if (!edited) {
      this.numbers.follow(next, restarts);
      return;
    }
    const old = earlier.blocks.sum(edited.from, edited.to);
    const now = next.blocks.sum(edited.from, edited.nextTo);
    const lists = new Set(
      [...listEffects(old.lists), ...listEffects(now.lists)].map(([list]) => list)
    );
    if (lists.size === 0) {
      this.numbers.follow(next, restarts);
      return;
    }
    const through = earlier.blocks.before(edited.to);
    const nextThrough = next.blocks.before(edited.nextTo);
    const counters = new Map<number, ListCounters>();
    for (const list of lists) counters.set(list, this.countersBefore(earlier, edited.to, list));
    const spent = new Map<number, Map<number, boolean>>();
    const note = (facts: StoryFacts): void => {
      for (const num of restartedNums(facts.listRestarts)) {
        const was = holdsRestart(through.listRestarts, num);
        const list = this.numbers.listOf(num);
        if (list === undefined || was === holdsRestart(nextThrough.listRestarts, num)) continue;
        const nums = spent.get(list) ?? new Map<number, boolean>();
        spent.set(list, nums.set(num, was));
      }
    };
    note(old);
    this.numbers.follow(next, restarts);
    note(now);
    const start = next.blocks.before(edited.from);
    for (const list of lists) {
      const from = itemCount(start.lists, list);
      const unfinished = this.pending.get(list);
      this.pending.set(
        list,
        unfinished
          ? { told: Math.min(from, unfinished.told), edited: 0, before: null, spent: new Map() }
          : {
              told: from,
              edited: itemCount(nextThrough.lists, list),
              before: counters.get(list)!,
              spent: spent.get(list) ?? new Map<number, boolean>(),
            }
      );
    }
  }

  /** Other styles or numbering: every list is told from its first item. */
  restart(): void {
    this.pending.clear();
    for (const [list] of listEffects(this.story.blocks.summary.lists))
      this.pending.set(list, { told: 0, edited: 0, before: null, spent: new Map() });
  }

  /** The next item that can have another number; null when all are told. */
  next(): NumberedPlace | null {
    for (const [list, pending] of this.pending) {
      for (;;) {
        const place = findPlace(this.story, (facts) => itemCount(facts.lists, list) > pending.told);
        const item = place && this.itemOf(place);
        if (!item) break;
        pending.told += 1;
        const counters = this.numbers.at(place, item);
        if (pending.before === null || pending.told <= pending.edited)
          return { place, item, counters };
        let restarted = false;
        if (item.restarts !== null) {
          const spent = holdsRestart(factsBefore(place).listRestarts, item.restarts);
          restarted = !(pending.spent.get(item.restarts) ?? spent);
          pending.spent.delete(item.restarts);
        }
        pending.before = countersAfter(pending.before, item, restarted);
        const same = counters.every((value, level) => value === pending.before![level]);
        if (!same) return { place, item, counters };
        if (pending.spent.size === 0) break;
      }
      this.pending.delete(list);
    }
    return null;
  }

  private countersBefore(story: StoryIndex, at: number, list: number): ListCounters {
    if (at === 0) return new Array<null>(9).fill(null);
    const block = story.blocks.get(at - 1)!;
    return this.numbers.through(list, { block, path: [{ index: story, at: at - 1 }] });
  }
}

function editedBlocks(earlier: StoryIndex, next: StoryIndex): EditedBlocks | null {
  const splices = childSplices(earlier.container.children, next.container.children);
  const [first, last] = [splices[0], splices[splices.length - 1]];
  return first && last ? { from: first.from, to: last.to, nextTo: last.nextTo } : null;
}
