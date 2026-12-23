// One typed key does the same work in a document of 50 pages and of 500.
//
// It does not yet: many steps still look at each page or paragraph. The limit below is what they
// add today. Lower it with each step that stops, and never raise it.

import { expect, setDefaultTimeout, test } from 'bun:test';
import { growingWork, measureKeyWork } from './key-work.ts';

// The page opens a document of 500 pages in a process of its own.
setDefaultTimeout(600_000);

/** Block runs that 450 more pages add to one key. */
const MOST_GROWTH = 85_000;

test('the work of a key does not grow with the document', async () => {
  const [short, long] = await measureKeyWork([50, 500]);
  expect(short!.pages).toBeGreaterThanOrEqual(50);
  expect(long!.pages).toBeGreaterThanOrEqual(500);
  const growing = growingWork(short!, long!);
  const growth = growing.reduce((sum, entry) => sum + entry.growth, 0);
  const largest = growing.slice(0, 15).map(({ name, growth: by }) => `${Math.round(by)} ${name}`);
  expect(growth, `The largest growth:\n${largest.join('\n')}`).toBeLessThanOrEqual(MOST_GROWTH);
});
