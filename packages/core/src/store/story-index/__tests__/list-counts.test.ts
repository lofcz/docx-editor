// Joined list counts against counting one item after the other.

import { expect, test } from 'bun:test';
import {
  joinListCounts,
  levelsOf,
  listItemCounts,
  NO_LISTS,
  type ListCounts,
} from '../list-counts.ts';

test('any grouping of the joins gives the numbers of a plain count', () => {
  let state = 5;
  const next = (below: number): number => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return Math.floor((state / 0x80000000) * below);
  };
  // Numbers on both sides of the slot borders, so that joins meet different heights.
  const lists = [0, 1, 31, 32, 33, 1023, 1024, 40_000, 0x7fffffff];
  const items = Array.from({ length: 400 }, () => [lists[next(lists.length)]!, next(9)] as const);
  const plain = new Map<number, number[]>();
  for (const [list, level] of items) {
    const levels = plain.get(list) ?? new Array<number>(9).fill(0);
    plain.set(list, levels);
    levels[level]! += 1;
    levels.fill(0, level + 1);
  }
  const joinAll = (from: number, to: number): ListCounts => {
    if (to === from) return NO_LISTS;
    if (to - from === 1) return listItemCounts(...items[from]!);
    const middle = from + next(to - from + 1);
    if (middle === from || middle === to) {
      const first = listItemCounts(...items[from]!);
      return joinListCounts(first, joinAll(from + 1, to));
    }
    return joinListCounts(joinAll(from, middle), joinAll(middle, to));
  };
  for (let round = 0; round < 20; round += 1) {
    const joined = joinAll(0, items.length);
    for (const list of lists)
      expect(levelsOf(joined, list)?.map((level) => level.count)).toEqual(plain.get(list));
    expect(levelsOf(joined, 2)).toBeUndefined();
    expect(levelsOf(joined, 5000)).toBeUndefined();
  }
});

test('refuses numbers that are no list number', () => {
  for (const list of [-1, 1.5, 2 ** 31, Number.NaN])
    expect(() => listItemCounts(list, 0)).toThrow(RangeError);
  expect(levelsOf(listItemCounts(3, 20), 3)![8]!.count).toBe(1);
  expect(levelsOf(NO_LISTS, 0)).toBeUndefined();
});
