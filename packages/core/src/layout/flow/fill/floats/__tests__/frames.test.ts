// Whole documents with text frames and drop caps through the layout entry, against the old driver.

import { expect, setDefaultTimeout, test } from 'bun:test';
import { layoutSemanticDocument } from '../../../../index.ts';
import { storedPages } from '../../../__tests__/stored-pages.ts';
import { outlineWithFloats, shown } from './float-outline.ts';
import { document, randomBody, type Wanted } from './frame-stories.ts';

setDefaultTimeout(120_000);

/**
 * Stories whose pages differ, for these reasons:
 * - The old driver shows a frame over text that has to wrap around it: all of 'text',
 *   'sections', and 11 and 31 of 'caps'.
 * - A frame placed on the page pushed its anchor to the next one, and the old driver keeps room for
 *   it on both pages: it leaves a page empty or half empty. All of 'page' but 6.
 * - 22 of 'caps': the paragraph and the one it keeps with fit on the page, which ends at 200 pt. The
 *   old driver sends its last two lines on. 6 of 'page': a frame after the chain takes the room
 *   that the chain was sent on for.
 */
const DIFFERENT: Readonly<Record<string, readonly string[]>> = {
  text: ['31/12', '39/15', '39/12'],
  page: [
    ...['3/15', '3/12', '6/12', '11/15', '11/12', '19/15', '19/12'],
    ...['27/15', '27/12', '30/15', '30/12', '31/15', '31/12', '36/12'],
  ],
  caps: ['11/12', '22/15', '31/12'],
  sections: ['30/15', '30/12'],
};

const REASONS: Readonly<Record<string, string>> = {
  text: 'the frame stood over text that wraps around it',
  page: 'a page stayed empty for a frame of the next one, or a chain was sent on for a frame',
  caps: 'the frame stood over text, or a chain that fits was split',
  sections: 'the frame stood over text that wraps around it',
};

const KINDS: Readonly<Record<string, Wanted>> = {
  text: { from: 'text' },
  page: { from: 'page' },
  caps: { from: 'text', caps: true },
  sections: { from: 'both', caps: true, sections: true },
};

const stored = storedPages(import.meta.dir, 'frames');

for (const [name, wanted] of Object.entries(KINDS))
  test(`frames, ${name}: the pages of the old driver`, () => {
    const different: string[] = [];
    let frames = 0;
    for (let seed = 1; seed <= 40; seed += 1)
      for (const mode of [15, 12]) {
        const { part, options } = document(randomBody(seed, wanted), mode);
        const layout = layoutSemanticDocument(part, 1, options);
        const { pages } = layout;
        const id = `${seed}/${mode}`;
        const isDifferent = DIFFERENT[name]!.includes(id);
        const reason = isDifferent ? REASONS[name]! : undefined;
        stored.expect(`${name} ${id}`, outlineWithFloats(layout), reason);
        const old = layoutSemanticDocument(part, 1, { ...options, comparedDriver: true });
        frames += pages
          .flatMap(({ fragments }) => fragments)
          .filter((fragment) => fragment.kind === 'paragraph' && fragment.positionedFrame).length;
        if (!Bun.deepEquals(shown(pages), shown(old.pages))) different.push(id);
      }
    expect(different).toEqual([...DIFFERENT[name]!]);
    expect(frames).toBeGreaterThan(150);
  });
