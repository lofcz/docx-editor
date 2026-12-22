// Random edits against a plain array: content, summaries, node widths, comparison by identity,
// and lookup by id. The counts at the end hold the cost of one edit in a long sequence.

import { describe, expect, test } from 'bun:test';
import {
  MAX_CHILDREN,
  MIN_CHILDREN,
  PersistentSequence,
  type Measure,
  type SequenceNode,
} from '../persistent-sequence.ts';
import { sequenceChanges } from '../sequence-diff.ts';
import { SequenceLocator } from '../sequence-locator.ts';

interface Item {
  readonly id: string;
  readonly text: number;
}
interface Total {
  readonly count: number;
  readonly text: number;
  /** Order matters here, so a summary built in the wrong order fails. */
  readonly ids: string;
}

let combines = 0;
let measures = 0;
const measure: Measure<Item, Total> = {
  empty: { count: 0, text: 0, ids: '' },
  measure: (item) => {
    measures += 1;
    return { count: 1, text: item.text, ids: item.id };
  },
  combine: (left, right) => {
    combines += 1;
    return {
      count: left.count + right.count,
      text: left.text + right.text,
      ids: left.ids + right.ids,
    };
  },
};

function random(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return Math.floor((state / 0x80000000) * below);
  };
}

let made = 0;
const items = (count: number, next: (below: number) => number): Item[] =>
  Array.from({ length: count }, () => ({ id: `${(made += 1)},`, text: next(9) }));

function checkNodes(node: SequenceNode<Item, Total>, isRoot = true): void {
  const width = (node.items ?? node.nodes!).length;
  expect(width).toBeLessThanOrEqual(MAX_CHILDREN);
  if (!isRoot) expect(width).toBeGreaterThanOrEqual(MIN_CHILDREN);
  if (!node.nodes) return;
  if (isRoot) expect(width).toBeGreaterThan(1);
  for (const child of node.nodes) {
    expect(child.height).toBe(node.height - 1);
    checkNodes(child, false);
  }
}

/** The new list made from the old one with the reported changes only. */
function replay(
  previous: readonly Item[],
  next: readonly Item[],
  changes: ReturnType<typeof sequenceChanges>
): Item[] {
  const out: Item[] = [];
  let from = 0;
  for (const change of changes) {
    out.push(...previous.slice(from, change.from));
    expect(out).toHaveLength(change.nextFrom);
    out.push(...next.slice(change.nextFrom, change.nextTo));
    from = change.to;
  }
  return [...out, ...previous.slice(from)];
}

describe('PersistentSequence', () => {
  for (const [name, start, steps, burst] of [
    ['small', 0, 400, 3],
    ['long', 3000, 150, 5],
    ['bulk', 500, 60, 900],
  ] as const) {
    test(`${name}: random edits equal an array, in every version`, () => {
      const next = random(start + 7);
      let plain = items(start, next);
      let sequence = PersistentSequence.from(measure, plain);
      const locator = new SequenceLocator<Item, Total>((item) => item.id);
      const versions = [{ plain, sequence }];
      for (let step = 0; step < steps; step += 1) {
        const from = next(plain.length + 1);
        const to = Math.min(plain.length, from + next(next(4) === 0 ? burst * 4 : 3));
        const added = items(next(burst + 1), next);
        const before = { plain, sequence };
        // Some edits move items instead of adding new ones.
        const moved = next(5) === 0 ? plain.slice(from, to) : added;
        plain = [...plain.slice(0, from), ...plain.slice(to)];
        const place = moved === added ? from : next(plain.length + 1);
        plain.splice(place, 0, ...moved);
        sequence =
          moved === added
            ? sequence.splice(from, to, added)
            : sequence.splice(from, to, []).splice(place, place, moved);

        checkNodes(sequence.root);
        expect(sequence.toArray()).toEqual(plain);
        expect(sequence.summary.ids).toBe(plain.map((item) => item.id).join(''));
        const changes = sequenceChanges(before.sequence, sequence);
        expect(replay(before.plain, plain, changes)).toEqual(plain);
        locator.adopt(sequence);
        for (let probe = 0; probe < 3 && plain.length > 0; probe += 1) {
          const at = next(plain.length);
          expect(sequence.get(at)).toBe(plain[at]!);
          expect(locator.indexOf(plain[at]!.id)).toBe(at);
          const prefix = plain.slice(0, at);
          expect(sequence.before(at).ids).toBe(prefix.map((item) => item.id).join(''));
          const end = at + next(plain.length - at + 1);
          expect([...sequence.iterate(at, end)]).toEqual(plain.slice(at, end));
          const target = next(sequence.summary.text + 1);
          let sum = 0;
          const index = plain.findIndex((item) => (sum += item.text) > target);
          const found = sequence.find((total) => total.text > target);
          expect(found?.index ?? -1).toBe(index);
          if (found) expect(found.before.count).toBe(index);
        }
        versions.push({ plain, sequence });
      }
      // Old versions are untouched, and the locator can go back to any of them.
      for (let probe = 0; probe < 25; probe += 1) {
        const old = versions[next(versions.length)]!;
        expect(old.sequence.toArray()).toEqual(old.plain);
        locator.adopt(old.sequence);
        const live = new Set(old.plain.map((item) => item.id));
        old.plain.forEach((item, index) => {
          if (index % 37 === 0) expect(locator.indexOf(item.id)).toBe(index);
        });
        for (const item of plain) if (!live.has(item.id)) expect(locator.indexOf(item.id)).toBe(-1);
        const changes = sequenceChanges(sequence, old.sequence);
        expect(replay(plain, old.plain, changes)).toEqual(old.plain);
      }
    });
  }

  test('one replaced item is one change of one item', () => {
    const next = random(3);
    const plain = items(5000, next);
    const sequence = PersistentSequence.from(measure, plain);
    for (const at of [0, 1, 2499, 4998, 4999]) {
      const edited = sequence.replace(at, { id: plain[at]!.id, text: 1 });
      expect(sequenceChanges(sequence, edited)).toEqual([
        { from: at, to: at + 1, nextFrom: at, nextTo: at + 1 },
      ]);
    }
    expect(sequence.replace(7, plain[7]!)).toBe(sequence);
    expect(sequenceChanges(sequence, sequence)).toEqual([]);
  });

  test('a moved item leaves the items it passed unchanged', () => {
    const plain = items(2000, random(5));
    const sequence = PersistentSequence.from(measure, plain);
    const moved = sequence.splice(10, 11, []).splice(1500, 1500, [plain[10]!]);
    expect(sequenceChanges(sequence, moved)).toEqual([
      { from: 10, to: 11, nextFrom: 10, nextTo: 10 },
      { from: 1501, to: 1501, nextFrom: 1500, nextTo: 1501 },
    ]);
  });

  test('refuses a range outside the sequence', () => {
    const sequence = PersistentSequence.from(measure, items(3, random(1)));
    expect(() => sequence.splice(2, 4, [])).toThrow(RangeError);
    expect(() => sequence.splice(2, 1, [])).toThrow(RangeError);
    expect(() => sequence.before(4)).toThrow(RangeError);
    expect(sequence.get(3)).toBeUndefined();
    expect(sequence.get(-1)).toBeUndefined();
  });

  test('an edit in ten times more items does not cost ten times more', () => {
    const cost = (count: number): number => {
      const next = random(11);
      const plain = items(count, next);
      let sequence = PersistentSequence.from(measure, plain);
      const locator = new SequenceLocator<Item, Total>((item) => item.id);
      locator.adopt(sequence);
      combines = 0;
      measures = 0;
      for (let step = 0; step < 100; step += 1) {
        const at = next(count);
        const edited = sequence.replace(at, { id: plain[at]!.id, text: step });
        sequenceChanges(sequence, edited);
        locator.adopt(edited);
        expect(locator.indexOf(plain[at]!.id)).toBe(at);
        edited.before(at);
        sequence = edited;
      }
      return combines + measures;
    };
    const short = cost(500);
    const long = cost(5000);
    expect(long).toBeLessThan(short * 2.5);
    // At most one node per level is made: MAX summaries for each, and as many to look one up.
    expect(long / 100).toBeLessThan(3 * 2 * 2 * MAX_CHILDREN);
  });
});
