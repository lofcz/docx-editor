// The filler gives the pages of the old driver, for random stories with tables: the same rows,
// lines, borders and tops, record by record.

import { expect, test } from 'bun:test';
import { bothWays, difference, story, type Mix } from './table-stories.ts';

const MIXES: Readonly<Record<string, Mix>> = {
  plain: {},
  keeps: { keeps: true },
  heights: { heights: true, keeps: true },
  breaks: { breaks: true, keeps: true },
  spacing: { spacing: true, heights: true },
  nested: { nested: true, keeps: true },
};

for (const [name, mix] of Object.entries(MIXES))
  test(`random tables break where the old driver breaks them: ${name}`, () => {
    const wrong: string[] = [];
    for (let seed = 1; seed <= 10; seed += 1)
      for (const mode of [15, 12]) {
        const { old, filled } = bothWays(story(seed, mix), mode);
        const found = difference(old, filled);
        if (found) wrong.push(`story ${seed}, mode ${mode}, ${found}`);
      }
    expect(wrong).toEqual([]);
  }, 120_000);
