// Columns, sections that share a sheet, and balanced columns, page by page as stored.

import { expect, setDefaultTimeout, test } from 'bun:test';
import { layoutSemanticDocument } from '../../../../index.ts';
import { pageOutline } from '../../../__tests__/page-outline.ts';
import { storedPages } from '../../../__tests__/stored-pages.ts';
import { columnDocument, randomStory, sectionProperties } from './column-stories.ts';

setDefaultTimeout(120_000);

const stored = storedPages(import.meta.dir, 'columns');

function layoutOf(body: string, mode: number) {
  const { part, options } = columnDocument(body, mode);
  return layoutSemanticDocument(part, 1, options);
}

/** Stories with a section that finds no room on a sheet: see `COUNTED` in `document-flow.test.ts`. */
const COUNTED: ReadonlySet<string> = new Set([
  ...[7, 11, 13, 19, 21, 29, 35].flatMap((seed) => [`text ${seed}/15`, `text ${seed}/12`]),
  'text 27/12',
  ...[1, 7, 13, 29].flatMap((seed) => [`marks ${seed}/15`, `marks ${seed}/12`]),
]);

for (const [name, kind, emptyMarks] of [
  ['random sections with columns', 'text', false],
  ['empty marks that end sections', 'marks', true],
] as const)
  test(name, () => {
    for (let seed = 1; seed <= 40; seed += 1)
      for (const mode of [15, 12]) {
        const layout = layoutOf(randomStory(seed, { emptyMarks }), mode);
        const story = `${kind} ${seed}/${mode}`;
        stored.expect(story, pageOutline(layout), COUNTED.has(story) ? 'counted' : undefined);
      }
  });

test('an empty paragraph crosses the bottom margin only before a recorded page break', () => {
  const line = (run: string) =>
    `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${run}</w:p>`;
  const text = (before = '') => line(`<w:r>${before}<w:t>words of text</w:t></w:r>`);
  const story = (next: string) =>
    text().repeat(15) + line('') + next + sectionProperties('nextPage');
  for (const [next, count] of [
    [text('<w:lastRenderedPageBreak/>'), 16],
    [text(), 15],
  ] as const)
    expect(layoutOf(story(next), 15).pages[0]!.fragments).toHaveLength(count);
});

test('one line alone in balanced columns stands in the first column on every page', () => {
  const line = (properties: string) =>
    `<w:p><w:pPr>${properties}</w:pPr><w:r><w:t>words of text</w:t></w:r></w:p>`;
  const balanced = sectionProperties('continuous', { columns: 2 });
  const { pages } = layoutOf(
    line('') +
      line(`<w:pageBreakBefore/><w:spacing w:before="180" w:after="80"/>${balanced}`) +
      line('') +
      sectionProperties('continuous'),
    12
  );
  // The engine before left the first column empty after its first page.
  expect(pages[1]!.fragments[0]!.box.x).toBe(0);
});
