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

/** Stories whose pages change with it, by seed and mode. */
const INNER_HEADERS = ['3 15', '3 12', '4 12', '6 15', '6 12', '7 15', '7 12', '9 15', '9 12']
  .concat(['10 15', '10 12', '11 15', '11 12'])
  .map((own) => `keeps ${own}`);
const AS_WORD_BREAKS =
  'A table in a cell with a header row breaks where it stands, as Word prints it (nested-table-pagination.test.ts). The engine before kept it whole.';

for (const [name, mix] of Object.entries(MIXES))
  test(`random tables stand where they stood: ${name}`, () => {
    for (let seed = 1; seed <= 12; seed += 1)
      for (const mode of [15, 12]) {
        const { shown } = laidOut(story(seed, mix), mode);
        const own = `${name} ${seed} ${mode}`;
        stored.expect(own, shown, INNER_HEADERS.includes(own) ? AS_WORD_BREAKS : undefined);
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
