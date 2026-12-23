// Text beside pictures, page by page as stored.
//
// Where a picture and its anchor push each other off a page, the engine before this one made a page
// that is wrong to look at: the picture lay over text, or text left a gap for a picture that stood
// on the next page. Here the anchor moves on with its picture and the text above keeps its place.

import { setDefaultTimeout, test } from 'bun:test';
import { layoutSemanticDocument } from '../../../../index.ts';
import { storedPages } from '../../../__tests__/stored-pages.ts';
import { outlineWithFloats } from './float-outline.ts';
import { pictureDocument, randomStory } from './float-stories.ts';

setDefaultTimeout(120_000);

const stored = storedPages(import.meta.dir, 'drawings');
const REASON = 'a picture stood over text, or text left a gap for a picture of the next page';
const DIFFERENT: readonly string[] = [
  ...[7, 13, 17, 23, 24, 25, 30].flatMap((seed) => [`fixed ${seed}/15`, `fixed ${seed}/12`]),
  ...['back 12/15', 'back 12/12', 'back 25/12', 'back 27/15', 'back 27/12'],
];

for (const [name, kind, seeds] of [
  ['below or beside their anchor', 'after', 50],
  ['fixed to the page', 'fixed', 30],
  ['raised above their anchor', 'back', 30],
] as const)
  test(`pictures ${name}`, () => {
    for (let seed = 1; seed <= seeds; seed += 1)
      for (const mode of [15, 12]) {
        const story = `${kind} ${seed}/${mode}`;
        const { part, options } = pictureDocument(randomStory(seed, [kind]), mode);
        const layout = layoutSemanticDocument(part, 1, options);
        const reason = DIFFERENT.includes(story) ? REASON : undefined;
        stored.expect(story, outlineWithFloats(layout), reason);
      }
  });
