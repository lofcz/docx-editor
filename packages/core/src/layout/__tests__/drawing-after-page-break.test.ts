// A drawing after the last page break of its paragraph stands on the page of that break, as the
// paragraph mark does. No line follows the break, so the drawing hangs on the line that holds it.

import { expect, test } from 'bun:test';
import {
  paragraph,
  picture,
  pictureDocument,
  words,
  type Picture,
} from '../flow/fill/floats/__tests__/float-stories.ts';
import { layoutSemanticDocument } from '../index.ts';

const BREAK = '<w:r><w:br w:type="page"/></w:r>';

/** On which pages the picture stands, and how many there are. */
function pagesOf(lead: string, wrap: Picture['wrap'], after = '', height = 60) {
  const drawing = picture(1, { wrap, from: 'paragraph', x: 0, y: 0, width: 60, height });
  const { part, options } = pictureDocument(
    paragraph(words(2)) + paragraph(lead + drawing + after) + paragraph(words(3)),
    15
  );
  const { pages } = layoutSemanticDocument(part, 1, options);
  const shown = pages.flatMap(({ anchoredDrawings = [] }, at) => anchoredDrawings.map(() => at));
  return { shown, count: pages.length };
}

for (const wrap of ['none', 'square', 'topAndBottom'] as const)
  test(`a ${wrap} picture after page breaks shows once`, () => {
    expect(pagesOf(BREAK, wrap)).toEqual({ shown: [0], count: 2 });
    expect(pagesOf(words(1) + BREAK, wrap)).toEqual({ shown: [0], count: 2 });
    expect(pagesOf(BREAK + BREAK, wrap)).toEqual({ shown: [1], count: 3 });
    // With text after it, the picture goes on with the text.
    expect(pagesOf(BREAK, wrap, words(1))).toEqual({ shown: [1], count: 2 });
  });

test('a picture almost as tall as the page shows too', () => {
  expect(pagesOf(BREAK + BREAK, 'square', '', 190)).toEqual({ shown: [1], count: 3 });
});
