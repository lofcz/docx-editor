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

let derived = 0;
/**
 * How often two long lists were compared because no record led from one to the other. Zero for
 * edits through the edit primitives; tests hold that.
 * @internal
 */
export const derivedChildSplices = (): number => derived;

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
  let splices: ChildSplices;
  if (found) splices = exact(found, previous, next);
  else {
    derived += 1;
    splices = comparedChildren(previous, next);
  }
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
