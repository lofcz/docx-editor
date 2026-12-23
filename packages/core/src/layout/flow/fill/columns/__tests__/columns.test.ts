// Columns, sections that share a sheet, and balanced columns, page by page against the old driver.

import { expect, test } from 'bun:test';
import { bothWays, randomStory, sectionProperties } from './column-stories.ts';

test('random sections with columns fill the pages of the old driver', () => {
  for (let seed = 1; seed <= 40; seed += 1)
    for (const mode of [15, 12]) {
      const { old, filled } = bothWays(randomStory(seed), mode);
      expect({ seed, mode, pages: filled }).toEqual({ seed, mode, pages: old });
    }
}, 60_000);

test('one line alone in balanced columns stands in the first column on every page', () => {
  const line = (properties: string) =>
    `<w:p><w:pPr>${properties}</w:pPr><w:r><w:t>words of text</w:t></w:r></w:p>`;
  const balanced = sectionProperties('continuous', { columns: 2 });
  const { old, filled } = bothWays(
    line('') +
      line(`<w:pageBreakBefore/><w:spacing w:before="180" w:after="80"/>${balanced}`) +
      line('') +
      sectionProperties('continuous'),
    12
  );
  const columnOf = (pages: typeof filled) => (pages[1]![0]![3] === 0 ? 'first' : 'second');
  expect(columnOf(filled)).toBe('first');
  // An intended difference: the old driver leaves the first column empty after its first page.
  expect(columnOf(old)).toBe('second');
});
