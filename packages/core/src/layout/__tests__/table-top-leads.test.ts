// The leads of the tables of a section go on from version to version. They have to equal those that
// are read from all blocks.

import { expect, test } from 'bun:test';
import { changedRun } from '../block-run.ts';
import { tableTopLeads } from '../cell-edge-neighbours.ts';
import type { PreparedBlock } from '../section-prepass-types.ts';
import { randomFrom } from '../flow/__tests__/toy-story.ts';

let rows = 0;
/** What the leads read of a prepared block. */
const block = (random: (below: number) => number): PreparedBlock =>
  (random(3) === 0
    ? { kind: 'table', opening: random(5) === 0 ? {} : { rowId: `row ${(rows += 1)}` } }
    : {
        kind: 'paragraph',
        styleId: ['Normal', 'Heading', null][random(3)],
      }) as unknown as PreparedBlock;

test('leads carried over edits equal those read anew', () => {
  for (let seed = 1; seed <= 40; seed += 1) {
    const random = randomFrom(seed);
    let blocks: readonly PreparedBlock[] = Array.from({ length: 30 }, () => block(random));
    let leads = tableTopLeads(blocks, undefined);
    for (let edit = 0; edit < 25; edit += 1) {
      const next = blocks.slice();
      const at = random(next.length + 1);
      next.splice(at, random(3), ...Array.from({ length: random(3) }, () => block(random)));
      const change = { from: blocks, run: changedRun(blocks, next) };
      const carried = tableTopLeads(next, undefined, change);
      const anew = tableTopLeads(next.slice(), undefined);
      expect(new Map([...carried].sort())).toEqual(new Map([...anew].sort()));
      if (Bun.deepEquals(new Map([...leads].sort()), new Map([...anew].sort())))
        expect(carried).toBe(leads);
      [blocks, leads] = [next, carried];
    }
  }
});
