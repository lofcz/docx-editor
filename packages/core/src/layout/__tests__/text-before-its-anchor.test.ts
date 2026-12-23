// The lines of a paragraph before the picture that it anchors.
//
// A picture at a place of the page stands there whatever its paragraph does (`wp:positionV`,
// ECMA-376 Part 1, 20.4.2.11). So the text before the anchor character leaves it free like the text
// after it: on both sides, and below it where neither side has room. An anchor further on in the
// paragraph changes nothing about the pictures of other paragraphs either.

import { expect, test } from 'bun:test';
import { layoutUnderFloat, loadBody, squareWrapZone } from './float-over-table-harness.ts';
import { linesOf } from '../semantic-records.ts';

const PAGE = { width: 200, height: 400, margin: { top: 10, right: 10, bottom: 10, left: 10 } };
const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const WORDS = 'aa bb cc dd ee ff gg hh ii jj kk ll mm nn '.repeat(3);

interface Picture {
  /** The paragraph that anchors it, at its end. */
  readonly on: number;
  readonly top: number;
  readonly height: number;
  readonly left: number;
  readonly width: number;
}

function linesBeside(body: string, pictures: readonly Picture[]) {
  const source = loadBody(body);
  const paragraphs = source.root.children[0]!.children;
  const zones = pictures.map(({ on, ...band }, index) =>
    squareWrapZone({
      ...band,
      anchorParagraphId: paragraphs[on]!.id,
      drawingNodeId: `float-${index}`,
    })
  );
  const layout = layoutUnderFloat(source, new Map([[0, zones]]), PAGE);
  expect(layout.pages).toHaveLength(1);
  expect(layout.pages[0]!.anchoredDrawings).toHaveLength(pictures.length);
  return linesOf(layout);
}

type Line = ReturnType<typeof linesBeside>[number];
const crosses = ({ box }: Line, { top, height }: Picture): boolean =>
  box.y < top + height && box.y + box.height > top;

test('text before the anchor takes every passage beside a picture on the page', () => {
  const picture = { on: 0, top: 0, height: 30, left: 20, width: 30 };
  const lines = linesBeside(p(WORDS), [picture, { ...picture, left: 100 }]);
  const beside = lines.slice(0, -1).filter((line) => crosses(line, picture));
  expect(beside.length).toBeGreaterThan(1);
  for (const { spans } of beside) {
    const starts = spans.filter(({ text }) => text.trim()).map(({ box }) => box.x);
    for (const [from, to] of [
      [0, 20],
      [50, 100],
      [130, 180],
    ] as const)
      expect(starts.some((x) => x >= from && x < to)).toBe(true);
  }
});

for (const top of [0, 6, 20])
  test(`text before the anchor clears a picture as wide as the text, ${top} pt down the page`, () => {
    const picture = { on: 0, top, height: 80, left: 0, width: 180 };
    for (const text of ['aa', WORDS]) {
      const lines = linesBeside(p(text), [picture]);
      expect(lines.filter((line) => crosses(line, picture))).toEqual([]);
    }
  });

test('a picture at the end of a paragraph leaves it below the picture of another one', () => {
  const above = { on: 0, top: 20, height: 40, left: 0, width: 180 };
  const own = { on: 1, top: 200, height: 20, left: 0, width: 20 };
  const body = p('lead') + p(WORDS);
  const lines = linesBeside(body, [above, own]);
  expect(lines.filter((line) => crosses(line, above))).toEqual([]);
  const places = (all: readonly Line[]) =>
    all.map(({ box, spans }) => [box.y, spans.map(({ text }) => text).join('')]);
  expect(places(lines)).toEqual(places(linesBeside(body, [above])));
});
