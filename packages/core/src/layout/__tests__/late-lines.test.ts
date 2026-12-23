// The line records of a paragraph are made when somebody reads them, and are the ones that a
// layout without this would hold.
import { afterEach, expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import { bodyLinePlacementTestRecorder } from '../body-line-placement.ts';
import { layoutSemanticDocument, type PageGeometry } from '../index.ts';
import { createFixedMeasurer } from '../fixed-measurer.ts';
import { documentOrder, everyStoryOrder } from '../document-order.ts';
import { lateLinesOf, lineCountOf } from '../late-lines.ts';
import { createSessionBreakCache } from '../layout-cache.ts';
import { createLayoutSession } from '../layout-session.ts';
import { paragraphContentBounds } from '../paragraph-content-bounds.ts';
import { hitIndex } from '../semantic-hit-index.ts';
import type { PageRecord, ParagraphFragmentRecord, SemanticLayout } from '../semantic-records.ts';
import { sheetWeight } from '../../output/semantic-paint-sheets.ts';

const GEOMETRY: PageGeometry = {
  width: 300,
  height: 200,
  margin: { top: 20, right: 20, bottom: 20, left: 20 },
};
const SENTENCE = 'Several plain words that take more than one line of a narrow page. ';
const ALIGNED = ['left', 'center', 'right', 'both'];

const load = (first: string): OoxmlPart => {
  const paragraph = (text: string, properties = '') =>
    `<w:p><w:pPr>${properties}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const read = readOoxmlPart(
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${
      paragraph(first) +
      Array.from({ length: 24 }, (_, at) =>
        paragraph(
          `${at} ${SENTENCE.repeat((at % 3) + 1)}`,
          `<w:spacing w:before="${(at % 2) * 120}"/><w:ind w:firstLine="${(at % 5) * 100}"/><w:jc w:val="${ALIGNED[at % 4]}"/>`
        )
      ).join('')
    }</w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  return read.part;
};

const measurer = createFixedMeasurer(6, 14);
const session = () => ({
  cache: createSessionBreakCache<never>(),
  session: createLayoutSession(),
  producer: 'late-lines',
});
const lay = (part: OoxmlPart, revision: number, own = session()): SemanticLayout =>
  layoutSemanticDocument(part, revision, { measurer, geometry: GEOMETRY, ...own });
const textOf = (layout: SemanticLayout): ParagraphFragmentRecord[] =>
  layout.pages.flatMap(({ fragments }) =>
    fragments.filter((fragment) => fragment.kind === 'paragraph')
  );

let recorder: ReturnType<typeof bodyLinePlacementTestRecorder> | null = null;
afterEach(() => {
  recorder?.dispose();
  recorder = null;
});

test('a layout places no line, and a read places the lines of its paragraph', () => {
  recorder = bodyLinePlacementTestRecorder();
  const fragments = textOf(lay(load('Opening.'), 1));
  expect(fragments.length).toBeGreaterThan(24);
  expect(recorder.placed).toBe(0);
  const [, second] = fragments;
  const { lines } = second!;
  expect(recorder.placed).toBe(lineCountOf(second!));
  expect(lines).toHaveLength(lineCountOf(second!));
  expect(second!.lines).toBe(lines);
  expect(recorder.placed).toBe(lines.length);
});

test('questions about the whole document place no line', () => {
  recorder = bodyLinePlacementTestRecorder();
  const layout = lay(load('Opening.'), 1);
  const order = documentOrder(layout);
  const everywhere = everyStoryOrder(layout);
  const weights = layout.pages.map(sheetWeight);
  const { lastLineIdOfParagraph } = hitIndex(layout);
  expect(recorder.placed).toBe(0);
  // The same questions about pages with their lines at hand.
  const withLines = (page: PageRecord): PageRecord => ({
    ...page,
    fragments: page.fragments.map((fragment) => ({ ...fragment })),
  });
  const plain = { ...layout, pages: layout.pages.map(withLines) };
  expect(order).toHaveLength(25);
  expect(documentOrder(plain)).toEqual(order);
  expect(everyStoryOrder(plain)).toEqual(everywhere);
  expect(plain.pages.map(sheetWeight)).toEqual(weights);
  expect(hitIndex(plain).lastLineIdOfParagraph).toEqual(lastLineIdOfParagraph);
});

test('what a page knows without the lines is what the lines say', () => {
  for (const fragment of textOf(lay(load('Opening.'), 1))) {
    const { source, top } = lateLinesOf(fragment)!;
    const bounds = paragraphContentBounds(fragment);
    const { lines, box, spacing } = fragment;
    const last = lines[lines.length - 1]!;
    expect(source.count).toBe(lines.length);
    expect(source.spans()).toBe(lines.reduce((sum, { spans }) => sum + spans.length, 0));
    expect(source.lastId()).toBe(last.id);
    expect(lines[0]!.box.y).toBe(top);
    expect(source.bottomFrom(top)).toBe(last.box.y + last.box.height);
    expect(box.y + box.height).toBeCloseTo(last.box.y + last.box.height + spacing.after, 6);
    expect(fragment.range.end).toBe(last.range.end);
    // A copy has its lines at hand, so its bounds are read from them.
    expect(lateLinesOf({ ...fragment })).toBeUndefined();
    expect(paragraphContentBounds({ ...fragment })).toEqual(bounds);
  }
});

test('paragraphs that an edit above moves have the lines of a new layout', () => {
  const own = session();
  const before = lay(load('Opening.'), 1, own);
  // Some lines were read before the edit and some were not.
  textOf(before).forEach((fragment, at) => at % 2 && fragment.lines);
  const edited = load(SENTENCE);
  const moved = lay(edited, 2, own);
  const fresh = lay(edited, 2);
  expect(textOf(moved).map(({ lines }) => lines)).toEqual(textOf(fresh).map(({ lines }) => lines));
  expect(moved.pages.map(({ fragments }) => fragments)).toEqual(
    fresh.pages.map(({ fragments }) => fragments)
  );
});
