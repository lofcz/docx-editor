// An ordered list that keeps every version, with a summary of each run of items.
//
// A long story is one list of thousands of blocks. An array answers "what comes before block
// 4,000" only by reading 4,000 blocks, and a new version of it costs a copy. This is a B+ tree:
// items sit in the leaves, each node carries the combined summary of the items below it, and a
// change copies only the nodes from the changed leaf to the root. Everything else is shared
// with the version before, so two versions can be compared by identity
// (`sequence-diff.ts`) and an undo gets its old nodes back.
//
// Every node except the root holds MIN to MAX children, so the depth is logarithmic whatever
// the order of the edits. A copied node keeps its key: a reader that follows versions
// (`sequence-locator.ts`) then only reads the copies.

/** How the summaries of a sequence are made. `combine` must be associative, with `empty` neutral. */
export interface Measure<T, S> {
  readonly empty: S;
  measure(item: T): S;
  combine(left: S, right: S): S;
}

/** A leaf holds items; every other node holds nodes of the height below. */
export interface SequenceNode<T, S> {
  /** Stays the same when an edit copies the node. */
  readonly key: number;
  /** 0 for a leaf. */
  readonly height: number;
  /** Items below this node. */
  readonly size: number;
  readonly summary: S;
  readonly items: readonly T[] | null;
  readonly nodes: readonly SequenceNode<T, S>[] | null;
}

/** An item with its place, and the summary of all items before it. */
export interface SequencePosition<T, S> {
  readonly index: number;
  readonly item: T;
  readonly before: S;
}

export const MAX_CHILDREN = 32;
export const MIN_CHILDREN = 12;
/** Fill of nodes built in bulk: room for insertions before a node splits. */
const BULK_CHILDREN = 24;

let nextKey = 1;

const widthOf = (node: SequenceNode<unknown, unknown>): number =>
  (node.items ?? node.nodes!).length;

/** An immutable sequence. Every change returns a new one. */
export class PersistentSequence<T, S> {
  private constructor(
    readonly measure: Measure<T, S>,
    readonly root: SequenceNode<T, S>
  ) {}

  static from<T, S>(measure: Measure<T, S>, items: Iterable<T>): PersistentSequence<T, S> {
    const builder = new Builder(measure);
    return new PersistentSequence(measure, builder.root(builder.leaves([...items])));
  }

  get size(): number {
    return this.root.size;
  }

  /** The summary of all items. */
  get summary(): S {
    return this.root.summary;
  }

  get(index: number): T | undefined {
    if (!Number.isInteger(index) || index < 0 || index >= this.size) return undefined;
    let node = this.root;
    let at = index;
    while (node.nodes) {
      const child = node.nodes.find((candidate) => {
        if (at < candidate.size) return true;
        at -= candidate.size;
        return false;
      });
      node = child!;
    }
    return node.items![at];
  }

  /** The combined summary of the items before `index`. */
  before(index: number): S {
    this.checkRange(index, index);
    const { combine, measure } = this.measure;
    let summary = this.measure.empty;
    let node = this.root;
    let at = index;
    for (;;) {
      if (at >= node.size) return combine(summary, node.summary);
      if (node.items) {
        for (let i = 0; i < at; i += 1) summary = combine(summary, measure(node.items[i]!));
        return summary;
      }
      let inside: SequenceNode<T, S> | undefined;
      for (const child of node.nodes!) {
        if (at < child.size) {
          inside = child;
          break;
        }
        at -= child.size;
        summary = combine(summary, child.summary);
      }
      node = inside!;
    }
  }

  /** The combined summary of the items `[from, to)`. */
  sum(from: number, to: number): S {
    this.checkRange(from, to);
    return from === to ? this.measure.empty : this.sumWithin(this.root, from, to);
  }

  private sumWithin(node: SequenceNode<T, S>, from: number, to: number): S {
    if (from <= 0 && to >= node.size) return node.summary;
    const { combine, measure } = this.measure;
    let summary = this.measure.empty;
    if (node.items) {
      for (let i = Math.max(0, from); i < Math.min(to, node.size); i += 1)
        summary = combine(summary, measure(node.items[i]!));
      return summary;
    }
    let start = 0;
    for (const child of node.nodes!) {
      if (start >= to) break;
      if (start + child.size > from)
        summary = combine(summary, this.sumWithin(child, from - start, to - start));
      start += child.size;
    }
    return summary;
  }

  /**
   * The first item at which `reached` holds for the summary of all items up to and including
   * it. `reached` must stay true once it is true; null when it never is.
   */
  find(reached: (summary: S) => boolean): SequencePosition<T, S> | null {
    const { combine, measure } = this.measure;
    if (this.size === 0 || !reached(this.summary)) return null;
    let before = this.measure.empty;
    let index = 0;
    let node = this.root;
    while (node.nodes) {
      let inside = node.nodes[node.nodes.length - 1]!;
      for (const child of node.nodes) {
        const through = combine(before, child.summary);
        if (reached(through)) {
          inside = child;
          break;
        }
        before = through;
        index += child.size;
      }
      node = inside;
    }
    for (const item of node.items!) {
      const through = combine(before, measure(item));
      if (reached(through)) return { index, item, before };
      before = through;
      index += 1;
    }
    return null;
  }

  /** The items of `[from, to)`, in order. */
  *iterate(from = 0, to = this.size): Generator<T, void> {
    this.checkRange(from, to);
    yield* iterateNode(this.root, from, to);
  }

  /** The items for which `holds`, reading only nodes whose combined summary holds it too. */
  *select(
    holds: (summary: S) => boolean
  ): Generator<{ readonly index: number; readonly item: T }, void> {
    yield* selectNode(this.root, 0, holds, this.measure);
  }

  toArray(): T[] {
    return [...this.iterate()];
  }

  /** This sequence with the items of `[from, to)` replaced by `items`. */
  splice(from: number, to: number, items: readonly T[]): PersistentSequence<T, S> {
    this.checkRange(from, to);
    if (from === to && items.length === 0) return this;
    const builder = new Builder(this.measure);
    return new PersistentSequence(
      this.measure,
      builder.root(builder.splice(this.root, from, to, items))
    );
  }

  /** This sequence with another item at `index`; the same sequence for the same item. */
  replace(index: number, item: T): PersistentSequence<T, S> {
    if (this.get(index) === item && index < this.size) return this;
    return this.splice(index, index + 1, [item]);
  }

  private checkRange(from: number, to: number): void {
    if (!Number.isInteger(from) || !Number.isInteger(to) || from < 0 || to < from || to > this.size)
      throw new RangeError(`Range [${from}, ${to}) is outside a sequence of ${this.size}.`);
  }
}

function* iterateNode<T, S>(
  node: SequenceNode<T, S>,
  from: number,
  to: number
): Generator<T, void> {
  if (from >= to) return;
  if (node.items) {
    for (let index = from; index < to; index += 1) yield node.items[index]!;
    return;
  }
  let start = 0;
  for (const child of node.nodes!) {
    if (start >= to) return;
    if (start + child.size > from)
      yield* iterateNode(child, Math.max(0, from - start), Math.min(child.size, to - start));
    start += child.size;
  }
}

function* selectNode<T, S>(
  node: SequenceNode<T, S>,
  start: number,
  holds: (summary: S) => boolean,
  measure: Measure<T, S>
): Generator<{ readonly index: number; readonly item: T }, void> {
  if (!holds(node.summary)) return;
  let index = start;
  if (node.items) {
    for (const item of node.items) {
      if (holds(measure.measure(item))) yield { index, item };
      index += 1;
    }
    return;
  }
  for (const child of node.nodes!) {
    yield* selectNode(child, index, holds, measure);
    index += child.size;
  }
}

/** Makes nodes, and keeps every node but the root between MIN and MAX children. */
class Builder<T, S> {
  constructor(private readonly measure: Measure<T, S>) {}

  leaves(items: readonly T[]): SequenceNode<T, S>[] {
    return parts(items).map((part) => this.leaf(part));
  }

  /** One root over nodes of one height. */
  root(level: readonly SequenceNode<T, S>[]): SequenceNode<T, S> {
    let nodes = level;
    while (nodes.length > 1) nodes = parts(nodes).map((part) => this.parent(part));
    let root = nodes[0] ?? this.leaf([]);
    while (root.nodes?.length === 1) root = root.nodes[0]!;
    return root;
  }

  /**
   * `node` with `[from, to)` replaced: nodes of the same height, none when nothing is left.
   * A returned node can hold fewer than MIN children; the level above balances it.
   */
  splice(
    node: SequenceNode<T, S>,
    from: number,
    to: number,
    items: readonly T[]
  ): SequenceNode<T, S>[] {
    if (node.items) {
      const next = [...node.items.slice(0, from), ...items, ...node.items.slice(to)];
      if (next.length === 0) return [];
      return parts(next).map((part, index) => this.leaf(part, index === 0 ? node.key : undefined));
    }
    const children = node.nodes!;
    const next: SequenceNode<T, S>[] = [];
    let start = 0;
    let placed = false;
    children.forEach((child, index) => {
      const end = start + child.size;
      // The insertion goes to the child that holds `from`; at the end, to the last child.
      const takes = !placed && (from < end || index === children.length - 1);
      if (takes || (from < end && to > start)) {
        const inner = this.splice(
          child,
          clamp(from - start, 0, child.size),
          clamp(to - start, 0, child.size),
          takes ? items : []
        );
        for (const made of inner) next.push(made);
        placed ||= takes;
      } else next.push(child);
      start = end;
    });
    const balanced = this.balance(next);
    if (balanced.length === 0) return [];
    return parts(balanced).map((part, index) =>
      this.parent(part, index === 0 ? node.key : undefined)
    );
  }

  /** Join each node with too few children to its neighbour. */
  private balance(nodes: SequenceNode<T, S>[]): SequenceNode<T, S>[] {
    let index = 0;
    while (nodes.length > 1 && index < nodes.length) {
      if (widthOf(nodes[index]!) >= MIN_CHILDREN) {
        index += 1;
        continue;
      }
      const left = index > 0 ? index - 1 : index;
      nodes.splice(left, 2, ...this.join(nodes[left]!, nodes[left + 1]!));
      index = left;
    }
    return nodes;
  }

  /** The children of two neighbours in one node, or in two of about equal width. */
  private join(left: SequenceNode<T, S>, right: SequenceNode<T, S>): SequenceNode<T, S>[] {
    if (left.items) {
      const items = [...left.items, ...right.items!];
      if (items.length <= MAX_CHILDREN) return [this.leaf(items, left.key)];
      const middle = items.length >> 1;
      return [
        this.leaf(items.slice(0, middle), left.key),
        this.leaf(items.slice(middle), right.key),
      ];
    }
    // A child at the seam can itself be too small: it had no neighbour to join before.
    const nodes = this.balance([...left.nodes!, ...right.nodes!]);
    if (nodes.length <= MAX_CHILDREN) return [this.parent(nodes, left.key)];
    const middle = nodes.length >> 1;
    return [
      this.parent(nodes.slice(0, middle), left.key),
      this.parent(nodes.slice(middle), right.key),
    ];
  }

  /**
   * The summaries in one, joined in pairs, then the pairs in pairs. A copied node joins all but
   * one path of the same halves again, so a measure that remembers its large joins answers
   * them from memory.
   */
  private combined(summaries: S[]): S {
    let level = summaries;
    while (level.length > 1) {
      const pairs: S[] = [];
      for (let at = 0; at < level.length; at += 2)
        pairs.push(
          at + 1 < level.length ? this.measure.combine(level[at]!, level[at + 1]!) : level[at]!
        );
      level = pairs;
    }
    return level[0] ?? this.measure.empty;
  }

  private leaf(items: readonly T[], key = nextKey++): SequenceNode<T, S> {
    const summary = this.combined(items.map((item) => this.measure.measure(item)));
    return { key, height: 0, size: items.length, summary, items, nodes: null };
  }

  private parent(nodes: readonly SequenceNode<T, S>[], key = nextKey++): SequenceNode<T, S> {
    const summary = this.combined(nodes.map((node) => node.summary));
    const size = nodes.reduce((sum, node) => sum + node.size, 0);
    return { key, height: nodes[0]!.height + 1, size, summary, items: null, nodes };
  }
}

const clamp = (value: number, low: number, high: number): number =>
  Math.min(high, Math.max(low, value));

/** `list` in runs of at most MAX; more than one run only with at least MIN in each. */
function parts<V>(list: readonly V[]): (readonly V[])[] {
  if (list.length === 0) return [];
  if (list.length <= MAX_CHILDREN) return [list];
  const count = Math.ceil(list.length / BULK_CHILDREN);
  const out: V[][] = [];
  for (let part = 0; part < count; part += 1)
    out.push(
      list.slice(
        Math.floor((part * list.length) / count),
        Math.floor(((part + 1) * list.length) / count)
      )
    );
  return out;
}
