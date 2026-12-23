// The keep chains of the old driver. This file goes with `pagination-keep-chains.ts`; what the
// pages show of a long chain is in `long-keep-chains.test.ts`.

import { describe, expect, test } from 'bun:test';
import { indexedKeepSource, keepNextChains } from '../pagination-keep-chains.ts';
import {
  keepNextGroupNeed,
  keepNextPlan,
  keepNextTailLines,
  type KeepNextBlock,
  type KeepNextSource,
} from '../pagination-keeps.ts';

const kept = { keepNext: true, keepLines: false, widowControl: true };
const placement = {
  cursorY: 35,
  contentHeight: 170,
  lead: 0,
  pricedLead: 0,
  topExtent: 0,
};

test('long chains measure each member a bounded number of times across all tail decisions', () => {
  const blocks: KeepNextBlock[] = Array.from({ length: 5000 }, () => ({
    kind: 'paragraph',
    spacing: { before: 0, after: 0 },
    keeps: kept,
  }));
  let reads = 0;
  const chains = keepNextChains(
    {
      blocks,
      linesFor: () => {
        reads += 1;
        return [{ height: 0 }];
      },
    },
    15
  );
  for (let start = 0; start < blocks.length; start++) {
    chains.need(start, 0, placement);
    chains.tailBreak(start, 1, 0, 170);
  }
  expect(reads).toBeLessThan(blocks.length * 6);
});

describe('range summaries preserve paragraph split and spacing decisions', () => {
  for (const sumAdjacentSpacing of [false, true]) {
    test(`summed spacing=${sumAdjacentSpacing}`, () => {
      let seed = 79;
      const random = (max: number) => {
        seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
        return seed % max;
      };
      for (let trial = 0; trial < 40; trial++) {
        const blocks: KeepNextBlock[] = Array.from({ length: 45 }, (_, i) => ({
          kind: 'paragraph',
          spacing: { before: random(10), after: random(10) },
          keeps: { keepNext: i < 44, keepLines: random(3) === 0, widowControl: random(2) === 0 },
        }));
        const lines = blocks.map(() =>
          Array.from({ length: random(6) + 1 }, () => ({
            height: random(12) + 1,
            trailingSpacing: random(2),
          }))
        );
        const source: KeepNextSource = { blocks, linesFor: (at) => lines[at]!, sumAdjacentSpacing };
        const chains = keepNextChains(source, 15);
        // Every block through the last one belongs to one chain.
        const indexed = indexedKeepSource(
          source,
          blocks.map(() => blocks.length - 1)
        );
        for (let start = 0; start < blocks.length; start++) {
          // The summaries give the same plan: height, last whole member, and last that may split.
          for (const room of [40, 135, 400])
            expect(keepNextPlan({ ...indexed, start, carry: 3 }, room)).toEqual(
              keepNextPlan({ ...source, start, carry: 3 }, room)
            );
          expect(chains.need(start, 3, placement)).toEqual(
            keepNextGroupNeed(
              { ...source, start, carry: 3 },
              { ...placement, compatibilityMode: 15 }
            )
          );
          expect(chains.tailBreak(start, lines[start]!.length, 35, 170)).toBe(
            lines[start]!.length -
              keepNextTailLines({ ...source, start, carry: 0, headLead: 0 }, 135, 170, 15)
          );
        }
      }
    });
  }
});

test('a chain longer than thirty-two members reserves the complete group', () => {
  const blocks = Array.from({ length: 65 }, () => ({
    kind: 'paragraph',
    spacing: { before: 0, after: 0 },
    keeps: kept,
  }));
  const chains = keepNextChains({ blocks, linesFor: () => [{ height: 1 }] }, 15);
  expect(chains.need(0, 0, { ...placement, cursorY: 50, contentHeight: 100 })).toBe(65);
});

test('changing measurement contexts does not measure the remainder of an oversized chain', () => {
  const count = 2000;
  const blocks = Array.from({ length: count }, () => ({
    kind: 'paragraph',
    spacing: { before: 0, after: 0 },
    keeps: kept,
  }));
  let context = 0;
  let reads = 0;
  let skips = 0;
  const chains = keepNextChains(
    {
      blocks,
      contextKey: () => String(context),
      skipBlock: () => {
        skips += 1;
        return false;
      },
      linesFor: () => {
        reads += 1;
        return [{ height: 14 }];
      },
    },
    15
  );
  for (context = 0; context < count; context++) {
    chains.tailBreak(context, 1, 0, 170);
  }
  expect(reads).toBeLessThan(count * 35);
  expect(skips).toBeLessThan(count * 45);
});

test('a cursor-dependent member does not keep stale line measurements', () => {
  const blocks = Array.from({ length: 20 }, (_, at) => ({
    kind: 'paragraph',
    spacing: { before: 0, after: 0 },
    keeps: { ...kept, keepNext: at < 19 },
  }));
  let height = 1;
  const source = {
    blocks,
    dynamicBlock: (at: number) => at === 10,
    linesFor: (at: number) => [{ height: at === 10 ? height : 1 }],
  };
  const chains = keepNextChains(source, 15);
  expect(chains.need(0, 0, placement)).toBe(20);
  height = 100;
  expect(chains.need(0, 0, placement)).toBe(119);
});
