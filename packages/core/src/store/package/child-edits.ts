// Which children an edit changed.
//
// An edit builds a new list of children that shares every other child with the list before it.
// A reader that keeps an answer per child only needs the changed ones. Finding them by comparing
// two lists costs the width of the parent, and w:body (CT_Body, ECMA-376 Part 1, 17.2.2) of a
// long document has thousands of children. The edit knows the place, so it records it here.
//
// The records form paths between versions of a list. An edit records one step from the list it
// read. A commit joins the steps of its edits to one, from the committed list to the next one.
// Steps are read in both directions, so an undo costs as little as the edit did.

import type { OoxmlNode } from './ooxml-tree.ts';
import { weakRefOf, type WeakRefOf } from './weak-ref.ts';

type Children = readonly OoxmlNode[];

/** Children `[from, to)` of the earlier list became `[nextFrom, nextTo)` of the later one. */
export interface ChildSplice {
  readonly from: number;
  readonly to: number;
  readonly nextFrom: number;
  readonly nextTo: number;
}

/** In order, and not touching each other: between two splices both lists hold the same nodes. */
export type ChildSplices = readonly ChildSplice[];

/** One version of a list. It stands for the list, so a path can pass a list that is gone. */
interface Version {
  /** Steps back to other versions, the most useful one first. */
  steps: readonly Step[];
  /** The list, when something was counted in it. */
  list?: WeakRefOf<Children>;
  /** Edits since a commit or a comparison, which bounds the versions that a list keeps. */
  depth: number;
}

interface Step {
  /** Weakly between commits: a list must not keep every earlier version of the document. */
  readonly to: Version | WeakRefOf<Version>;
  readonly weak: boolean;
  readonly splices: ChildSplices;
}

/** Shorter lists are compared: that costs less than a record. */
const MIN_RECORDED_CHILDREN = 64;
/** The children of most table cells are tested again: that costs less than keeping the answer. */
const MIN_KEPT_CHILDREN = 3;
/** Edits of one transaction. A longer path is cut, and the two lists are compared once. */
const MAX_PATH = 8192;
/** The committed list before this one, and the state that an undo of a longer gesture restores. */
const MAX_KEPT_STEPS = 4;

const versions = new WeakMap<Children, Version>();

function versionOf(list: Children): Version {
  let version = versions.get(list);
  if (!version) versions.set(list, (version = { steps: [], depth: 0 }));
  return version;
}

/** Record that an edit made `next` from `previous`. */
export function recordChildSplices(
  previous: Children,
  next: Children,
  splices: ChildSplices
): void {
  if (Math.max(previous.length, next.length) < MIN_RECORDED_CHILDREN || previous === next) return;
  const from = versionOf(previous);
  const to = versionOf(next);
  const cut = from.depth >= MAX_PATH;
  to.steps = cut ? [] : [{ to: from, weak: false, splices }];
  to.depth = cut ? 0 : from.depth + 1;
}

/**
 * Record that `next` is `previous` with other properties in front and one run of children written
 * anew, as a split and a join of w:p leave them (CT_P, ECMA-376 Part 1, 17.3.1.22).
 */
export function recordPropertiesAndRun(previous: Children, next: Children): void {
  const front = previous[0] !== next[0] && previous[0]?.id === next[0]?.id ? 1 : 0;
  const { first, oldPast, newPast } = comparedWindow(previous, next, front);
  const properties = { from: 0, to: front, nextFrom: 0, nextTo: front };
  const run = { from: first, to: oldPast, nextFrom: first, nextTo: newPast };
  // Splices do not touch: a run right behind the properties is one with them.
  const splices = first === front ? [{ ...run, from: 0, nextFrom: 0 }] : [properties, run];
  recordChildSplices(
    previous,
    next,
    splices.filter(({ from, to, nextTo }) => from < to || from < nextTo)
  );
}

let comparisons = 0;
/**
 * How often two long lists were compared because no writer said what changed. The edit primitives
 * know the place of their edit; tests hold which edits stay out.
 * @internal
 */
export const childListComparisons = (): number => comparisons;

/** The splices of a writer that built its list itself and does not say what changed in it. */
export function comparedByWriter(previous: Children, next: Children): ChildSplices {
  if (Math.max(previous.length, next.length) >= MIN_RECORDED_CHILDREN) comparisons += 1;
  return comparedChildren(previous, next);
}

/** What changed from `previous` to `next`. Lists without a record are compared once. */
export function childSplices(previous: Children, next: Children): ChildSplices {
  if (previous === next) return [];
  if (Math.max(previous.length, next.length) < MIN_RECORDED_CHILDREN)
    return comparedChildren(previous, next);
  const from = versionOf(previous);
  const to = versionOf(next);
  const direct = stepBetween(to, from) ?? reversed(stepBetween(from, to));
  if (direct) return direct;
  const found = pathBetween(to, from) ?? reversed(pathBetween(from, to));
  const splices = found ? exact(found, previous, next) : comparedByWriter(previous, next);
  addStep(to, from, splices);
  return splices;
}

/**
 * {@link childSplices} for a commit from `previous` to `next`: the edits between them are now
 * one step, and their own steps are let go.
 */
export function commitChildSplices(previous: Children, next: Children): ChildSplices {
  const splices = childSplices(previous, next);
  const version = versions.get(next);
  if (version) {
    version.steps = version.steps.filter((step) => step.weak);
    version.depth = 0;
  }
  return splices;
}

/** Where two versions of a list can differ: `[first, oldPast)` became `[first, newPast)`. */
export interface ChildWindow {
  readonly first: number;
  readonly oldPast: number;
  readonly newPast: number;
}

/** The window between the ends that both lists hold from the place `from` on, read from the ends. */
export function comparedWindow(previous: Children, next: Children, from = 0): ChildWindow {
  const shorter = Math.min(previous.length, next.length);
  let first = from;
  while (first < shorter && previous[first] === next[first]) first += 1;
  let oldPast = previous.length;
  let newPast = next.length;
  while (oldPast > first && newPast > first && previous[oldPast - 1] === next[newPast - 1]) {
    oldPast -= 1;
    newPast -= 1;
  }
  return { first, oldPast, newPast };
}

/** {@link comparedWindow} from the record of the edit, for a list that is long enough for one. */
export function changedWindow(previous: Children, next: Children): ChildWindow {
  if (Math.max(previous.length, next.length) < MIN_RECORDED_CHILDREN)
    return comparedWindow(previous, next);
  const splices = childSplices(previous, next);
  const last = splices[splices.length - 1];
  return last
    ? { first: splices[0]!.from, oldPast: last.to, newPast: last.nextTo }
    : { first: next.length, oldPast: next.length, newPast: next.length };
}

function addStep(at: Version, to: Version, splices: ChildSplices): void {
  const weak = at.steps.filter((step) => step.weak).slice(0, MAX_KEPT_STEPS - 1);
  at.steps = [
    { to: weakRefOf(to), weak: true, splices },
    ...weak,
    ...at.steps.filter((step) => !step.weak),
  ];
}

const targetOf = (step: Step): Version | undefined =>
  step.weak ? (step.to as WeakRefOf<Version>).deref() : (step.to as Version);

function stepBetween(at: Version, goal: Version): ChildSplices | undefined {
  return at.steps.find((step) => step.weak && targetOf(step) === goal)?.splices;
}

/** Follow recorded steps from `at` back to `goal`; the splices lead from `goal` to `at`. */
function pathBetween(at: Version, goal: Version): ChildSplices | undefined {
  const reachedBy = new Map<Version, { readonly from: Version; readonly splices: ChildSplices }>();
  const open: Version[] = [at];
  for (let index = 0; index < open.length && index < MAX_PATH; index += 1) {
    const version = open[index]!;
    if (version === goal) {
      const steps: ChildSplices[] = [];
      for (let on = version; on !== at;) {
        const step = reachedBy.get(on)!;
        steps.push(step.splices);
        on = step.from;
      }
      return joined(steps);
    }
    for (const step of version.steps) {
      const target = targetOf(step);
      if (!target || target === at || reachedBy.has(target)) continue;
      reachedBy.set(target, { from: version, splices: step.splices });
      open.push(target);
    }
  }
  return undefined;
}

/** Steps in order as one. Joined in pairs, so many edits of one transaction cost little more. */
function joined(steps: readonly ChildSplices[]): ChildSplices {
  let level = steps;
  while (level.length > 1) {
    const pairs: ChildSplices[] = [];
    for (let at = 0; at < level.length; at += 2)
      pairs.push(at + 1 < level.length ? joinSplices(level[at]!, level[at + 1]!) : level[at]!);
    level = pairs;
  }
  return level[0] ?? [];
}

function reversed(splices: ChildSplices | undefined): ChildSplices | undefined {
  return splices && reverseSplices(splices);
}

/** The same change, seen from the later list. */
export function reverseSplices(splices: ChildSplices): ChildSplices {
  return splices.map(({ from, to, nextFrom, nextTo }) => ({
    from: nextFrom,
    to: nextTo,
    nextFrom: from,
    nextTo: to,
  }));
}

/** The change of `first` followed by `second`. Changes that touch in the list between join. */
export function joinSplices(first: ChildSplices, second: ChildSplices): ChildSplices {
  const out: ChildSplice[] = [];
  // How far a place in the middle list is from its place in the first and in the last list,
  // after the splices that are already joined.
  let back = 0;
  let ahead = 0;
  let i = 0;
  let j = 0;
  while (i < first.length || j < second.length) {
    const a = first[i];
    const b = second[j];
    const start = Math.min(a ? a.nextFrom : Infinity, b ? b.from : Infinity);
    let end = start;
    const from = start + back;
    const nextFrom = start + ahead;
    for (;;) {
      const nextA = first[i];
      const nextB = second[j];
      if (nextA && nextA.nextFrom <= end) {
        end = Math.max(end, nextA.nextTo);
        back = nextA.to - nextA.nextTo;
        i += 1;
      } else if (nextB && nextB.from <= end) {
        end = Math.max(end, nextB.to);
        ahead = nextB.nextTo - nextB.to;
        j += 1;
      } else break;
    }
    const splice = { from, to: end + back, nextFrom, nextTo: end + ahead };
    if (splice.from < splice.to || splice.nextFrom < splice.nextTo) out.push(splice);
  }
  return out;
}

/** Leave out nodes at the ends of a splice that both lists hold: an edit can be taken back. */
function exact(splices: ChildSplices, previous: Children, next: Children): ChildSplices {
  return splices.flatMap((splice): ChildSplices => {
    const { to, nextTo } = splice;
    let { from, nextFrom } = splice;
    while (from < to && nextFrom < nextTo && previous[from] === next[nextFrom]) {
      from += 1;
      nextFrom += 1;
    }
    if (to - from <= 1 && nextTo - nextFrom <= 1)
      return from < to || nextFrom < nextTo ? [{ from, to, nextFrom, nextTo }] : [];
    return comparedWithin(previous, next, from, to, nextFrom, nextTo);
  });
}

/**
 * Counts the children of a list that a test holds for, and carries the count to the next version
 * of the list: it reads the children that an edit changed. The test must always give one answer
 * for one node.
 */
export class ChildCounter {
  private readonly counts = new WeakMap<Children, number>();

  constructor(private readonly test: (child: OoxmlNode) => boolean) {}

  count(children: Children): number {
    if (children.length < MIN_KEPT_CHILDREN) return this.within(children, 0, children.length);
    let count = this.counts.get(children);
    if (count === undefined) {
      const long = children.length >= MIN_RECORDED_CHILDREN;
      count =
        (long ? this.carried(children) : undefined) ?? this.within(children, 0, children.length);
      this.counts.set(children, count);
      if (long) versionOf(children).list ??= weakRefOf(children);
    }
    return count;
  }

  private carried(children: Children): number | undefined {
    for (const previous of earlierLists(children)) {
      const known = this.counts.get(previous);
      if (known === undefined) continue;
      let count = known;
      for (const { from, to, nextFrom, nextTo } of childSplices(previous, children))
        count += this.within(children, nextFrom, nextTo) - this.within(previous, from, to);
      return count;
    }
    return undefined;
  }

  private within(children: Children, from: number, to: number): number {
    let count = 0;
    for (let at = from; at < to; at += 1) if (this.test(children[at]!)) count += 1;
    return count;
  }
}

/**
 * Where the children stand that a test holds for, in order. Carried like {@link ChildCounter}, for
 * tests that hold for few children of a long list.
 */
export class ChildFinder {
  private readonly found = new WeakMap<Children, readonly number[]>();

  constructor(private readonly test: (child: OoxmlNode) => boolean) {}

  in(children: Children): readonly number[] {
    let places = this.found.get(children);
    if (!places) {
      places = this.carried(children) ?? this.within(children, 0, children.length);
      this.found.set(children, places);
      if (children.length >= MIN_RECORDED_CHILDREN)
        versionOf(children).list ??= weakRefOf(children);
    }
    return places;
  }

  private carried(children: Children): readonly number[] | undefined {
    if (children.length < MIN_RECORDED_CHILDREN) return undefined;
    for (const previous of earlierLists(children)) {
      const known = this.found.get(previous);
      if (!known) continue;
      const places: number[] = [];
      let at = 0;
      let moved = 0;
      for (const { from, to, nextFrom, nextTo } of childSplices(previous, children)) {
        for (; at < known.length && known[at]! < from; at += 1) places.push(known[at]! + moved);
        while (at < known.length && known[at]! < to) at += 1;
        places.push(...this.within(children, nextFrom, nextTo));
        moved = nextTo - to;
      }
      for (; at < known.length; at += 1) places.push(known[at]! + moved);
      return places;
    }
    return undefined;
  }

  private within(children: Children, from: number, to: number): number[] {
    const places: number[] = [];
    for (let at = from; at < to; at += 1) if (this.test(children[at]!)) places.push(at);
    return places;
  }
}

/**
 * The texts that a test gives for the children, joined. An edit that leaves the texts of its
 * children as they were leaves the whole as it was, so it reads only those children. The test must
 * always give one answer for one node.
 */
export class ChildText {
  private readonly texts = new WeakMap<Children, string>();

  constructor(
    private readonly textOf: (child: OoxmlNode) => string,
    private readonly separator: string
  ) {}

  of(children: Children): string {
    let text = this.texts.get(children);
    if (text === undefined) {
      text = this.carried(children) ?? this.within(children, 0, children.length);
      this.texts.set(children, text);
      if (children.length >= MIN_RECORDED_CHILDREN)
        versionOf(children).list ??= weakRefOf(children);
    }
    return text;
  }

  private carried(children: Children): string | undefined {
    if (children.length < MIN_RECORDED_CHILDREN) return undefined;
    for (const previous of earlierLists(children)) {
      const known = this.texts.get(previous);
      if (known === undefined) continue;
      const same = childSplices(previous, children).every(
        ({ from, to, nextFrom, nextTo }) =>
          this.within(previous, from, to) === this.within(children, nextFrom, nextTo)
      );
      return same ? known : undefined;
    }
    return undefined;
  }

  /** The texts that are not empty, joined. */
  private within(children: Children, from: number, to: number): string {
    const texts: string[] = [];
    for (let at = from; at < to; at += 1) {
      const text = this.textOf(children[at]!);
      if (text !== '') texts.push(text);
    }
    return texts.join(this.separator);
  }
}

interface NameHolders {
  readonly count: number;
  /** The place of the first child that gives the name, or of the last one when read backwards. */
  readonly first: number;
}

interface KnownNames {
  readonly names: readonly string[];
  readonly holders: ReadonlyMap<string, NameHolders>;
}

const NO_NAMES: readonly string[] = [];

const sameNames = (left: readonly string[], right: readonly string[]): boolean =>
  left === right || (left.length === right.length && left.every((name, at) => name === right[at]));

/**
 * The names that the children give, each once, in the order they first appear. How many children
 * give a name is counted, so an edit reads only the children it changed, and a name goes with the
 * last child that gave it. The test must always give one answer for one node.
 */
export class ChildNames {
  private readonly known = new WeakMap<Children, KnownNames>();

  constructor(
    private readonly namesOf: (child: OoxmlNode) => readonly string[],
    /** Read the children from the last one to the first. */
    private readonly backwards = false
  ) {}

  of(children: Children): readonly string[] {
    let known = this.known.get(children);
    if (!known) {
      const long = children.length >= MIN_RECORDED_CHILDREN;
      known = (long ? this.carried(children) : undefined) ?? this.counted(children);
      if (!long) return known.names;
      this.known.set(children, known);
      versionOf(children).list ??= weakRefOf(children);
    }
    return known.names;
  }

  private isBefore(left: number, right: number): boolean {
    return this.backwards ? left > right : left < right;
  }

  private counted(children: Children): KnownNames {
    const holders = new Map<string, NameHolders>();
    for (let at = 0; at < children.length; at += 1) this.add(holders, children[at]!, at);
    return { names: this.inOrder(children, holders), holders };
  }

  private add(holders: Map<string, NameHolders>, child: OoxmlNode, at: number): void {
    for (const name of this.namesOf(child)) {
      const held = holders.get(name);
      const first = held && !this.isBefore(at, held.first) ? held.first : at;
      holders.set(name, { count: (held?.count ?? 0) + 1, first });
    }
  }

  private inOrder(
    children: Children,
    holders: ReadonlyMap<string, NameHolders>
  ): readonly string[] {
    if (holders.size === 0) return NO_NAMES;
    const places = new Set<number>();
    for (const { first } of holders.values()) places.add(first);
    const names = new Set<string>();
    for (const at of [...places].sort((a, b) => (this.backwards ? b - a : a - b)))
      for (const name of this.namesOf(children[at]!)) names.add(name);
    return [...names];
  }

  private carried(children: Children): KnownNames | undefined {
    for (const previous of earlierLists(children)) {
      const known = this.known.get(previous);
      if (!known) continue;
      const splices = childSplices(previous, children);
      return this.standsAfter(previous, children, splices)
        ? known
        : this.after(known, previous, children, splices);
    }
    return undefined;
  }

  /** Every changed child gives the names of the child it replaces. */
  private standsAfter(previous: Children, children: Children, splices: ChildSplices): boolean {
    return splices.every(({ from, to, nextFrom, nextTo }) => {
      if (to - from !== nextTo - nextFrom) return false;
      for (let at = from; at < to; at += 1)
        if (!sameNames(this.namesOf(previous[at]!), this.namesOf(children[nextFrom + at - from]!)))
          return false;
      return true;
    });
  }

  private after(
    known: KnownNames,
    previous: Children,
    children: Children,
    splices: ChildSplices
  ): KnownNames {
    const nowhere = this.backwards ? -1 : Infinity;
    const holders = new Map<string, NameHolders>();
    /** Names whose first child is gone, and the splice that took it. */
    const lost = new Map<string, ChildSplice>();
    for (const [name, { count, first }] of known.holders) {
      let place = first;
      for (const splice of splices) {
        if (first < splice.from) break;
        if (first < splice.to) {
          lost.set(name, splice);
          place = nowhere;
          break;
        }
        place = first + splice.nextTo - splice.to;
      }
      holders.set(name, { count, first: place });
    }
    for (const { from, to } of splices)
      for (let at = from; at < to; at += 1)
        for (const name of this.namesOf(previous[at]!)) {
          const { count, first } = holders.get(name)!;
          holders.set(name, { count: count - 1, first });
        }
    for (const { nextFrom, nextTo } of splices)
      for (let at = nextFrom; at < nextTo; at += 1) this.add(holders, children[at]!, at);
    for (const [name, { count }] of holders) if (count === 0) holders.delete(name);
    for (const [name, splice] of lost) {
      const held = holders.get(name);
      if (!held) continue;
      const step = this.backwards ? -1 : 1;
      let at = this.backwards ? splice.nextTo - 1 : splice.nextFrom;
      while (this.isBefore(at, held.first) && !this.namesOf(children[at]!).includes(name))
        at += step;
      if (this.isBefore(at, held.first)) holders.set(name, { count: held.count, first: at });
    }
    const names = this.inOrder(children, holders);
    return { names: sameNames(names, known.names) ? known.names : names, holders };
  }
}

/** Earlier versions of a list that still exist, the nearest first. */
function* earlierLists(children: Children): Generator<Children, void> {
  const start = versions.get(children);
  if (!start) return;
  const seen = new Set<Version>([start]);
  for (const version of seen) {
    if (seen.size > MAX_PATH) return;
    const list = version === start ? undefined : version.list?.deref();
    if (list) yield list;
    for (const step of version.steps) {
      const target = targetOf(step);
      if (target) seen.add(target);
    }
  }
}

/** What changed between two lists, by comparing them. */
export function comparedChildren(previous: Children, next: Children): ChildSplices {
  return comparedWithin(previous, next, 0, previous.length, 0, next.length);
}

function comparedWithin(
  previous: Children,
  next: Children,
  from: number,
  to: number,
  nextFrom: number,
  nextTo: number
): ChildSplices {
  while (from < to && nextFrom < nextTo && previous[from] === next[nextFrom]) {
    from += 1;
    nextFrom += 1;
  }
  while (from < to && nextFrom < nextTo && previous[to - 1] === next[nextTo - 1]) {
    to -= 1;
    nextTo -= 1;
  }
  if (from === to && nextFrom === nextTo) return [];
  if (from === to || nextFrom === nextTo || (to - from === 1 && nextTo - nextFrom === 1))
    return [{ from, to, nextFrom, nextTo }];
  const out: ChildSplice[] = [];
  let at = from;
  let nextAt = nextFrom;
  for (const [kept, nextKept] of [
    ...longestKept(previous, next, from, to, nextFrom, nextTo),
    [to, nextTo] as const,
  ]) {
    if (kept > at || nextKept > nextAt)
      out.push({ from: at, to: kept, nextFrom: nextAt, nextTo: nextKept });
    at = kept + 1;
    nextAt = nextKept + 1;
  }
  return out;
}

/** The most nodes that both ranges hold in the same order, as pairs of places. */
function longestKept(
  previous: Children,
  next: Children,
  from: number,
  to: number,
  nextFrom: number,
  nextTo: number
): readonly (readonly [number, number])[] {
  const places = new Map<OoxmlNode, number>();
  for (let at = nextFrom; at < nextTo; at += 1) places.set(next[at]!, at);
  const pairs: (readonly [number, number])[] = [];
  const link: number[] = [];
  /** By length of a run: the pair that ends it with the lowest place. */
  const ends: number[] = [];
  for (let at = from; at < to; at += 1) {
    const place = places.get(previous[at]!);
    if (place === undefined) continue;
    let low = 0;
    let high = ends.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (pairs[ends[middle]!]![1] < place) low = middle + 1;
      else high = middle;
    }
    link.push(low > 0 ? ends[low - 1]! : -1);
    ends[low] = pairs.length;
    pairs.push([at, place]);
  }
  const kept: (readonly [number, number])[] = [];
  for (let at = ends.length > 0 ? ends[ends.length - 1]! : -1; at >= 0; at = link[at]!)
    kept.push(pairs[at]!);
  return kept.reverse();
}

/**
 * The indexes at which `next` holds another node than `previous`, in order. Undefined when the
 * lengths differ or when more than `limit` children changed.
 */
export function changedChildren(
  previous: Children,
  next: Children,
  limit: number
): readonly number[] | undefined {
  if (previous.length !== next.length) return undefined;
  const changed: number[] = [];
  const splices = childSplices(previous, next);
  // Between a removal and an insertion the kept nodes have other places.
  const first = splices[0];
  const last = splices[splices.length - 1];
  const moved = splices.some(
    ({ from, to, nextFrom, nextTo }) => from !== nextFrom || to !== nextTo
  );
  const ranges = moved ? [{ from: first!.from, to: last!.to }] : splices;
  for (const { from, to } of ranges)
    for (let index = from; index < to; index += 1) {
      if (moved && previous[index] === next[index]) continue;
      if (changed.length >= limit) return undefined;
      changed.push(index);
    }
  return changed;
}
