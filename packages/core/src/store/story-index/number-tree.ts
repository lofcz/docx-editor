// Values by whole number, shared between versions, that can be joined.
//
// The sums of a story hold, per run of blocks, what each list has counted and which styles are
// used. A long document has thousands of lists, and the upper nodes of a story hold all of them.
// So these values are a tree over the numbers: a join takes every part that only one side has as
// it is, and remembers the parts it made. After an edit it makes only the parts on the way to
// the numbers that the edit changed.

/** The values of the numbers that have one. */
export interface NumberTree<Leaf> {
  /** 0: a slot holds a value. Otherwise it holds a tree of the height below. */
  readonly height: number;
  /** Which of the 32 slots are used, as bits. `slots` holds only those, in order. */
  readonly used: number;
  readonly slots: readonly (NumberTree<Leaf> | Leaf)[];
}

const BITS = 5;
const WIDTH = 1 << BITS;

const EMPTY: NumberTree<never> = Object.freeze({ height: 0, used: 0, slots: [] });

/** Trees whose values join in one way. */
export class NumberTrees<Leaf> {
  readonly empty: NumberTree<Leaf> = EMPTY;
  private made = 0;
  /** Joins by their two halves. The halves are shared between versions, so the joins are too. */
  private readonly joined = new WeakMap<
    NumberTree<Leaf>,
    WeakMap<NumberTree<Leaf>, NumberTree<Leaf>>
  >();
  private readonly raises = new WeakMap<NumberTree<Leaf>, NumberTree<Leaf>>();

  constructor(private readonly joinValues: (left: Leaf, right: Leaf) => Leaf) {}

  /** Slots that joins wrote so far: the cost that tests hold. @internal */
  get writtenSlots(): number {
    return this.made;
  }

  /** The tree of one value. `number` is a whole number from 0, without large gaps. */
  of(number: number, value: Leaf): NumberTree<Leaf> {
    if (!Number.isInteger(number) || number < 0 || number > 0x7fffffff)
      throw new RangeError(`Not a whole number from 0: ${number}.`);
    let tree: NumberTree<Leaf> = single(0, number % WIDTH, value);
    for (let rest = Math.floor(number / WIDTH); rest > 0; rest = Math.floor(rest / WIDTH))
      tree = single(tree.height + 1, rest % WIDTH, tree);
    return tree;
  }

  get(tree: NumberTree<Leaf>, number: number): Leaf | undefined {
    if (Math.floor(number / WIDTH ** (tree.height + 1)) > 0) return undefined;
    let node = tree;
    for (;;) {
      const slot = Math.floor(number / WIDTH ** node.height) % WIDTH;
      if (!(node.used & (1 << slot))) return undefined;
      const value = node.slots[bitCount(node.used & ((1 << slot) - 1))]!;
      if (node.height === 0) return value as Leaf;
      node = value as NumberTree<Leaf>;
    }
  }

  /** The numbers with their values, in order. */
  *entries(tree: NumberTree<Leaf>, base = 0): Generator<readonly [number, Leaf], void> {
    let at = 0;
    for (let slot = 0; slot < WIDTH; slot += 1) {
      if (!(tree.used & (1 << slot))) continue;
      const value = tree.slots[at++]!;
      const number = base + slot * WIDTH ** tree.height;
      if (tree.height === 0) yield [number, value as Leaf];
      else yield* this.entries(value as NumberTree<Leaf>, number);
    }
  }

  /** The numbers whose values are not the same object or number in both trees. */
  *differing(a: NumberTree<Leaf>, b: NumberTree<Leaf>): Generator<number, void> {
    const height = Math.max(a.height, b.height);
    yield* this.differingBelow(this.raised(a, height), this.raised(b, height), 0);
  }

  private *differingBelow(
    a: NumberTree<Leaf>,
    b: NumberTree<Leaf>,
    base: number
  ): Generator<number, void> {
    if (a === b) return;
    let fromA = 0;
    let fromB = 0;
    for (let slot = 0; slot < WIDTH; slot += 1) {
      const bit = 1 << slot;
      const x = a.used & bit ? a.slots[fromA++]! : undefined;
      const y = b.used & bit ? b.slots[fromB++]! : undefined;
      if (x === y) continue;
      const number = base + slot * WIDTH ** a.height;
      if (a.height === 0) yield number;
      else
        yield* this.differingBelow(
          (x as NumberTree<Leaf>) ?? emptyAt(a.height - 1),
          (y as NumberTree<Leaf>) ?? emptyAt(a.height - 1),
          number
        );
    }
  }

  /** The values of a run followed by another. */
  join(left: NumberTree<Leaf>, right: NumberTree<Leaf>): NumberTree<Leaf> {
    if (right.used === 0) return left;
    if (left.used === 0) return right;
    const height = Math.max(left.height, right.height);
    return this.joinLevel(this.raised(left, height), this.raised(right, height));
  }

  private joinLevel(left: NumberTree<Leaf>, right: NumberTree<Leaf>): NumberTree<Leaf> {
    let known = this.joined.get(left);
    if (!known) this.joined.set(left, (known = new WeakMap()));
    const before = known.get(right);
    if (before) return before;
    const slots: (NumberTree<Leaf> | Leaf)[] = [];
    let fromLeft = 0;
    let fromRight = 0;
    for (let slot = 0; slot < WIDTH; slot += 1) {
      const bit = 1 << slot;
      const a = left.used & bit ? left.slots[fromLeft++]! : undefined;
      const b = right.used & bit ? right.slots[fromRight++]! : undefined;
      if (a !== undefined && b !== undefined)
        slots.push(
          left.height === 0
            ? this.joinValues(a as Leaf, b as Leaf)
            : this.joinLevel(a as NumberTree<Leaf>, b as NumberTree<Leaf>)
        );
      else if (a !== undefined || b !== undefined) slots.push((a ?? b)!);
    }
    this.made += slots.length;
    const both = { height: left.height, used: left.used | right.used, slots };
    known.set(right, both);
    return both;
  }

  /** The same values with more slots above, for a join with values of higher numbers. */
  private raised(tree: NumberTree<Leaf>, height: number): NumberTree<Leaf> {
    let node = tree;
    while (node.height < height) {
      let above = this.raises.get(node);
      if (!above) this.raises.set(node, (above = single(node.height + 1, 0, node)));
      node = above;
    }
    return node;
  }
}

const emptyAt = (height: number): NumberTree<never> => ({ height, used: 0, slots: [] });

function single<Leaf>(
  height: number,
  slot: number,
  value: NumberTree<Leaf> | Leaf
): NumberTree<Leaf> {
  return { height, used: 1 << slot, slots: [value] };
}

function bitCount(bits: number): number {
  let value = bits - ((bits >>> 1) & 0x55555555);
  value = (value & 0x33333333) + ((value >>> 2) & 0x33333333);
  return Math.imul((value + (value >>> 4)) & 0x0f0f0f0f, 0x01010101) >>> 24;
}
