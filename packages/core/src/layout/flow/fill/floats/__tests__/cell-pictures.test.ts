// Pictures in cells whose content moves after the rows stand, page by page as stored.

import { setDefaultTimeout, test } from 'bun:test';
import { layoutSemanticDocument } from '../../../../index.ts';
import { storedPages } from '../../../__tests__/stored-pages.ts';
import { CELL_STORIES, cellStory } from './cell-stories.ts';
import { outlineWithFloats } from './float-outline.ts';
import { document } from './frame-stories.ts';

setDefaultTimeout(120_000);

const stored = storedPages(import.meta.dir, 'cell-pictures');
/**
 * The text and its picture move each other in an aligned cell. The engine before stopped sooner: in
 * some cells it left a gap between the lines around the picture, and a row could change its page.
 */
const REASON = 'the engine before could leave a gap between the lines around a band';

for (const mode of [15, 12])
  test(`pictures in merged, aligned, repeated and split cells, mode ${mode}`, () => {
    for (const [name, story] of CELL_STORIES) {
      const { part, options } = document(cellStory(story), mode);
      const layout = layoutSemanticDocument(part, 1, options);
      const moves = story.wrap === 'topAndBottom' && story.align !== 'top';
      stored.expect(`${mode} ${name}`, outlineWithFloats(layout), moves ? REASON : undefined);
    }
  });
