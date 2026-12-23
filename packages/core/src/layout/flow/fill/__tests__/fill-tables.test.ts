// Random stories with tables: the rows of each page, their heights and the lines in their cells.
// The stored pages were those of the layout engine before this one, record by record.

import { expect, test } from 'bun:test';
import { storedPages } from '../../__tests__/stored-pages.ts';
import { laidOut, difference, story, type Mix } from './table-stories.ts';

const stored = storedPages(import.meta.dir, 'fill-tables');
const MIXES: Readonly<Record<string, Mix>> = {
  plain: {},
  keeps: { keeps: true, heights: true, breaks: true, nested: true },
  merges: { merges: true, keeps: true, heights: true, breaks: true },
  spacing: { spacing: true, merges: true, keeps: true },
};

for (const [name, mix] of Object.entries(MIXES))
  test(`random tables stand where they stood: ${name}`, () => {
    for (let seed = 1; seed <= 12; seed += 1)
      for (const mode of [15, 12]) {
        const { shown } = laidOut(story(seed, mix), mode);
        stored.expect(`${name} ${seed} ${mode}`, shown);
      }
  }, 120_000);

test('a page of a table follows from its token alone', () => {
  const wrong: string[] = [];
  for (const [name, mix] of Object.entries(MIXES))
    for (let seed = 1; seed <= 5; seed += 1)
      for (const mode of [15, 12]) {
        const { pages, alone } = laidOut(story(seed, mix), mode);
        const found = difference(pages, alone());
        if (found) wrong.push(`${name}, story ${seed}, mode ${mode}, ${found}`);
      }
  expect(wrong).toEqual([]);
}, 120_000);
