// The shared number tree against a plain map, for any grouping of the joins.

import { expect, test } from 'bun:test';
import { NumberTrees, type NumberTree } from '../number-tree.ts';

/** Numbers on both sides of the slot borders, so that joins meet different heights. */
const NUMBERS = [0, 1, 31, 32, 33, 1023, 1024, 40_000, 0x7fffffff];

function random(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return Math.floor((state / 0x80000000) * below);
  };
}

test('joins, reads, lists and compares like a map', () => {
  const next = random(5);
  const trees = new NumberTrees<string>((left, right) => left + right);
  const items = Array.from(
    { length: 300 },
    (_, at) => [NUMBERS[next(NUMBERS.length)]!, String.fromCharCode(97 + (at % 26))] as const
  );
  const joinAll = (from: number, to: number): NumberTree<string> => {
    if (to === from) return trees.empty;
    if (to - from === 1) return trees.of(...items[from]!);
    const middle = from + 1 + next(to - from - 1);
    return trees.join(joinAll(from, middle), joinAll(middle, to));
  };
  const plain = (from: number, to: number) => {
    const map = new Map<number, string>();
    for (const [number, text] of items.slice(from, to))
      map.set(number, (map.get(number) ?? '') + text);
    return map;
  };
  for (let round = 0; round < 30; round += 1) {
    const from = next(150);
    const to = from + 60 + next(90);
    const [tree, map] = [joinAll(from, to), plain(from, to)];
    expect(new Map(trees.entries(tree))).toEqual(map);
    for (const number of [...NUMBERS, 2, 5000])
      expect(trees.get(tree, number)).toBe(map.get(number)!);
    const other = plain(from, to - 40);
    const changed = [...new Set([...map.keys(), ...other.keys()])].filter(
      (number) => map.get(number) !== other.get(number)
    );
    const differing = [...trees.differing(tree, joinAll(from, to - 40))];
    expect(differing).toEqual(changed.sort((a, b) => a - b));
  }
});

test('refuses what is no whole number from 0', () => {
  const trees = new NumberTrees<number>((left, right) => left + right);
  for (const number of [-1, 1.5, 2 ** 31, Number.NaN])
    expect(() => trees.of(number, 1)).toThrow(RangeError);
});
