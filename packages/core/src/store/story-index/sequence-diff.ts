// What changed between two versions of a sequence, found by identity.
//
// Two versions share every node that no edit between them touched. The comparison opens only
// the nodes that are not shared, level by level, so one changed block in a long story costs the
// path to that block. It needs no record of the edits: it answers for an undo, for a replica's
// package, and for two versions with any number of edits between them.

import type { PersistentSequence, SequenceNode } from './persistent-sequence.ts';

/** Items `[from, to)` of the old version became items `[nextFrom, nextTo)` of the new one. */
export interface SequenceChange {
  readonly from: number;
  readonly to: number;
  readonly nextFrom: number;
  readonly nextTo: number;
}

/** A shared node, or one item, with its place. */
interface Piece {
  readonly identity: unknown;
  readonly at: number;
  readonly size: number;
}

/**
 * The changed ranges, in order, not touching each other. Outside them both versions hold the
 * same items in the same order. A moved run appears as a removal and an insertion.
 */
export function sequenceChanges<T, S>(
  previous: PersistentSequence<T, S>,
  next: PersistentSequence<T, S>
): readonly SequenceChange[] {
  if (previous.root === next.root) return [];
  const [before, after] = openUnshared(previous.root, next.root);
  return gaps(keptPairs(before, after), previous.size, next.size);
}

/** Both versions as runs of shared nodes and of single items. */
function openUnshared<T, S>(
  previous: SequenceNode<T, S>,
  next: SequenceNode<T, S>
): [Piece[], Piece[]] {
  type Open = { readonly node: SequenceNode<T, S>; readonly at: number; readonly shared: boolean };
  let left: Open[] = [{ node: previous, at: 0, shared: false }];
  let right: Open[] = [{ node: next, at: 0, shared: false }];
  // A node can only be shared with a node of its own height, so one height is settled at a time.
  for (let height = Math.max(previous.height, next.height); height >= 0; height -= 1) {
    const at = (list: readonly Open[]) =>
      new Set(
        list.filter((open) => !open.shared && open.node.height === height).map((open) => open.node)
      );
    const lefts = at(left);
    const rights = at(right);
    const settle = (list: readonly Open[], others: ReadonlySet<SequenceNode<T, S>>): Open[] =>
      list.flatMap((open): Open[] => {
        if (open.shared || open.node.height !== height) return [open];
        if (others.has(open.node)) return [{ ...open, shared: true }];
        if (height === 0) return [open];
        let start = open.at;
        return open.node.nodes!.map((node) => {
          const child = { node, at: start, shared: false };
          start += node.size;
          return child;
        });
      });
    left = settle(left, rights);
    right = settle(right, lefts);
  }
  const pieces = (list: readonly Open[]): Piece[] =>
    list.flatMap((open): Piece[] =>
      open.shared
        ? [{ identity: open.node, at: open.at, size: open.node.size }]
        : open.node.items!.map((item, index) => ({ identity: item, at: open.at + index, size: 1 }))
    );
  return [pieces(left), pieces(right)];
}

/** The largest set of pieces that both versions hold in the same order. */
function keptPairs(before: readonly Piece[], after: readonly Piece[]): [Piece, Piece][] {
  const places = new Map<unknown, number>();
  after.forEach((piece, index) => places.set(piece.identity, index));
  const pairs: { readonly old: Piece; readonly place: number }[] = [];
  for (const piece of before) {
    const place = places.get(piece.identity);
    if (place === undefined) continue;
    // An item that a version holds twice pairs once.
    places.delete(piece.identity);
    pairs.push({ old: piece, place });
  }
  // The heaviest increasing run of places. `best` is a prefix-maximum tree over the places.
  const best = new Int32Array(after.length + 1).fill(-1);
  const weight = new Float64Array(pairs.length);
  const link = new Int32Array(pairs.length).fill(-1);
  const heavier = (a: number, b: number): number =>
    a < 0 ? b : b < 0 || weight[a]! >= weight[b]! ? a : b;
  let last = -1;
  pairs.forEach(({ old, place }, index) => {
    let from = -1;
    for (let i = place; i > 0; i -= i & -i) from = heavier(from, best[i]!);
    weight[index] = old.size + (from < 0 ? 0 : weight[from]!);
    link[index] = from;
    for (let i = place + 1; i < best.length; i += i & -i) best[i] = heavier(best[i]!, index);
    last = heavier(last, index);
  });
  const kept: [Piece, Piece][] = [];
  for (let index = last; index >= 0; index = link[index]!)
    kept.push([pairs[index]!.old, after[pairs[index]!.place]!]);
  return kept.reverse();
}

function gaps(
  kept: readonly (readonly [Piece, Piece])[],
  size: number,
  nextSize: number
): SequenceChange[] {
  const changes: SequenceChange[] = [];
  let from = 0;
  let nextFrom = 0;
  const close = (to: number, nextTo: number): void => {
    if (to > from || nextTo > nextFrom) changes.push({ from, to, nextFrom, nextTo });
  };
  for (const [old, now] of kept) {
    close(old.at, now.at);
    from = old.at + old.size;
    nextFrom = now.at + now.size;
  }
  close(size, nextSize);
  return changes;
}
