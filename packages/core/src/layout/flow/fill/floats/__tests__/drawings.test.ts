// Text beside pictures, page by page against the old driver.

import { expect, test } from 'bun:test';
import { bothWays, randomStory } from './float-stories.ts';

/**
 * Where a picture and its anchor push each other off a page, the old driver publishes a page that
 * is wrong to look at: the picture lies over text, or text leaves a gap for a picture that stands
 * on the next page. Here the anchor moves on with its picture and the text above keeps its place.
 * So the pages are compared up to the first page where the old driver shows one of the two.
 */
function compare(seed: number, mode: number, kinds: Parameters<typeof randomStory>[1]): boolean {
  const { old, filled, connected, filledCoversText, coversText, leavesGap } = bothWays(
    randomStory(seed, kinds),
    mode
  );
  expect(connected).toBe(true);
  const count = Math.max(old.length, filled.length);
  for (let page = 0; page < count; page += 1) {
    if (page < filled.length && !(page < old.length && coversText(page)))
      expect({ seed, mode, page, covers: filledCoversText(page) }).toMatchObject({ covers: false });
    if (Bun.deepEquals(old[page], filled[page])) continue;
    const isWrong = [page - 1, page].some(
      (at) => at >= 0 && at < old.length && (coversText(at) || leavesGap(at))
    );
    if (isWrong) return false;
    expect({ seed, mode, page, ...filled[page] }).toEqual({ seed, mode, page, ...old[page] });
  }
  return true;
}

for (const [name, kinds, seeds, least] of [
  ['below or beside their anchor', ['after'], 50, 98],
  ['fixed to the page', ['fixed'], 30, 44],
  ['raised above their anchor', ['back'], 30, 48],
] as const)
  test(`pictures ${name}`, () => {
    let same = 0;
    for (let seed = 1; seed <= seeds; seed += 1)
      for (const mode of [15, 12]) if (compare(seed, mode, kinds)) same += 1;
    // Most stories have to be equal on all pages, or the comparison would say little.
    expect(same).toBeGreaterThanOrEqual(least);
  }, 60_000);
