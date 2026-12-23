import { expect, test } from 'bun:test';
import { changedRun, withRun } from '../block-run.ts';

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
