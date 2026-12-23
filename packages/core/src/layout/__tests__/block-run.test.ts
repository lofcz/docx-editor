import { expect, test } from 'bun:test';
import { changedRun, joinRuns, spliced, withRun, type BlockRun } from '../block-run.ts';

test('a replaced run gives the list that slices give, and is found again', () => {
  const list = Array.from({ length: 9 }, (_, at) => at);
  for (let from = 0; from <= list.length; from += 1)
    for (let before = from; before <= list.length; before += 1)
      for (let count = 0; count < 5; count += 1) {
        const now = Array.from({ length: count }, (_, at) => 100 + at);
        const next = withRun(list, from, before, now);
        expect(next).toEqual([...list.slice(0, from), ...now, ...list.slice(before)]);
        if (count > 0 && before > from)
          expect(changedRun(list, next)).toEqual({ from, before, after: from + count });
      }
  expect(list).toHaveLength(9);
});

/** A list that counts the reads of its items. */
function counted<Item extends object>(items: readonly Item[]) {
  const seen = { reads: 0 };
  const list = new Proxy(items, {
    get(target, key, receiver) {
      if (typeof key === 'string' && /^\d+$/.test(key)) seen.reads += 1;
      return Reflect.get(target, key, receiver) as unknown;
    },
  });
  return { list, seen };
}
const blocksOf = (count: number): { readonly at: number }[] =>
  Array.from({ length: count }, (_, at) => ({ at }));
/** The run as somebody finds it who knows nothing of how the list was made. */
const compared = <Item>(before: readonly Item[], after: readonly Item[]): BlockRun =>
  changedRun([...before], [...after]);

test('a second reader of the same two versions reads no block', () => {
  const blocks = blocksOf(400);
  const before = counted(blocks);
  const after = counted([...blocks.slice(0, 200), { at: -1 }, ...blocks.slice(201)]);
  const run = changedRun(before.list, after.list);
  expect(run).toEqual({ from: 200, before: 201, after: 201 });
  const reads = after.seen.reads;
  expect(reads).toBeGreaterThan(0);
  expect(changedRun(before.list, after.list)).toEqual(run);
  expect(after.seen.reads).toBe(reads);
  // A reader that asks more of the blocks compares them itself, and leaves the kept run alone.
  const without = changedRun(before.list, after.list, ({ at }) => at !== 100);
  expect(without).toEqual({ from: 100, before: 201, after: 201 });
  expect(changedRun(before.list, after.list)).toEqual(run);
  // The run holds for these two versions only.
  expect(changedRun(blocks.slice(0, 300), after.list)).toEqual({
    from: 200,
    before: 300,
    after: 400,
  });
});

test('runs of changes in a row are those that a comparison finds, or hold them', () => {
  const blocks = blocksOf(90);
  let seed = 7;
  const next = (below: number): number => (seed = (seed * 48271) % 2147483647) % below;
  for (let round = 0; round < 400; round += 1) {
    const change = (list: readonly { readonly at: number }[]) => {
      const from = next(list.length);
      const to = Math.min(list.length, from + next(4));
      // The first of them can stay. A story holds a block once.
      const now = [...list.slice(from, Math.min(to, from + next(2))), ...blocksOf(next(4))];
      return withRun(list, from, to, now);
    };
    const middle = change(blocks);
    const last = change(middle);
    expect(changedRun(blocks, middle)).toEqual(compared(blocks, middle));
    const run = joinRuns(changedRun(blocks, middle), changedRun(middle, last));
    expect([
      ...blocks.slice(0, run.from),
      ...last.slice(run.from, run.after),
      ...blocks.slice(run.before),
    ]).toEqual(last);
    const least = compared(blocks, last);
    if (least.from < last.length) expect(run.from).toBeLessThanOrEqual(least.from);
    expect(run.after - run.before).toBe(last.length - blocks.length);
  }
});

test('a copy that is still written to has no kept run', () => {
  const blocks = blocksOf(100);
  const next = spliced(blocks, 10, 11, [{ at: -1 }]);
  next[50] = { at: -2 };
  expect(changedRun(blocks, next)).toEqual({ from: 10, before: 51, after: 51 });
});
