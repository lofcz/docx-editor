import { expect, test } from 'bun:test';
import { loadBody, squareWrapZone, underFloats } from './float-over-table-harness.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
} from '../semantic-layout.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { serializeOoxmlPart, type OoxmlElement, type OoxmlPart } from '../../store/index.ts';
import { layoutContext, load } from './anchored-drawing-test-fixtures.ts';
import type { PendingLine } from '../paragraph-flow.ts';
import type { ParagraphFragmentRecord } from '../semantic-records.ts';

const text = 'abcdefghij abcdefghij abcdefghij';
const p = (value: string, props = '') =>
  `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="exact"/>${props}</w:pPr><w:r><w:t>${value}</w:t></w:r></w:p>`;
const spacing = (before: number, after = 0) =>
  `<w:spacing w:before="${before * 20}" w:after="${after * 20}" w:line="240" w:lineRule="exact"/>`;

function render(bodyXml: string, top: number, height = 25, pageHeight = 200) {
  const body = loadBody(bodyXml);
  const anchorParagraphId = body.root.children[0]!.children[0]!.id;
  const { part: source, inlineDrawingLayout } = underFloats(body, [
    squareWrapZone({ anchorParagraphId, top, height, left: 0, width: 90 }),
  ]);
  const options = {
    measurer: createFixedMeasurer(6, 12),
    geometry: { width: 180, height: pageHeight, margin: { top: 0, bottom: 0, left: 0, right: 0 } },
    inlineDrawingLayout,
  };
  const session = createLayoutSession();
  const cache = createParagraphLayoutCache<readonly PendingLine[]>();
  const cold = layoutSemanticDocument(source, 0, options);
  for (let revision = 0; revision < 2; revision++) {
    expect(layoutSemanticDocument(source, revision, { ...options, session, cache }).pages).toEqual(
      cold.pages
    );
  }
  return cold.pages.map((page) =>
    page.fragments.filter((f): f is ParagraphFragmentRecord => f.kind === 'paragraph')
  );
}

for (const top of [12, 40]) {
  test(`wrap uses the placed paragraph top with an exclusion beginning at ${top} pt`, () => {
    const para = render(p('Lead') + p(text, spacing(30)), top)[0]![1]!;
    expect(para.lines[0]!.box.y).toBe(42);
    expect(para.lines).toHaveLength(top === 12 ? 1 : 3);
    expect(para.lines[0]!.spans[0]!.box.x).toBe(top === 12 ? 0 : 90);
  });
}

test('before and after spacing collapse before selecting the wrap band', () => {
  const para = render(p('Lead', spacing(0, 20)) + p(text, spacing(30)), 40)[0]![1]!;
  expect(para.lines[0]!.box.y).toBe(42);
  expect(para.lines).toHaveLength(3);
  expect(para.lines[0]!.spans[0]!.box.x).toBe(90);
});

test('contextual spacing suppression keeps wrapping at the unspaced origin', () => {
  const sameStyle = '<w:pStyle w:val="Shared"/><w:contextualSpacing/>';
  const para = render(p('Lead', sameStyle) + p(text, sameStyle + spacing(30)), 40)[0]![1]!;
  expect(para.lines[0]!.box.y).toBe(12);
  expect(para.lines).toHaveLength(1);
  expect(para.lines[0]!.spans[0]!.box.x).toBe(0);
});

test('opening paragraph border clearance participates in the wrap origin', () => {
  const border = '<w:pBdr><w:top w:val="single" w:sz="16" w:space="4"/></w:pBdr>';
  const para = render(p('Lead') + p(text, border), 16)[0]![1]!;
  expect(para.lines[0]!.box.y).toBe(18);
  expect(para.lines).toHaveLength(3);
  expect(para.lines[0]!.spans[0]!.box.x).toBe(90);
});

test('continuation pages do not reapply paragraph before-spacing or the opening border', () => {
  const border = '<w:pBdr><w:top w:val="single" w:sz="16" w:space="4"/></w:pBdr>';
  const pages = render(
    p('Lead') + p(text.repeat(3), spacing(10) + border + '<w:widowControl w:val="0"/>'),
    25,
    100,
    65
  );
  expect(pages.length).toBeGreaterThan(1);
  expect(pages[0]![1]!.lines[0]!.box.y).toBe(28);
  expect(pages[1]![0]!.lines[0]!.box.y).toBe(0);
  expect(
    pages
      .flat()
      .slice(1)
      .flatMap((p) => p.lines)
      .flatMap((l) => l.spans)
      .map((s) => s.text)
      .join('')
  ).toBe(text.repeat(3));
});

test('a kept paragraph moved whole measures its opening border only once', () => {
  const border = '<w:pBdr><w:top w:val="single" w:sz="16" w:space="4"/></w:pBdr>';
  const body = loadBody(
    p('Lead', '<w:spacing w:after="0" w:line="800" w:lineRule="exact"/>') +
      p(text.repeat(3), border + '<w:keepLines/>')
  );
  const anchorParagraphId = body.root.children[0]!.children[1]!.id;
  const { part: source, inlineDrawingLayout } = underFloats(body, [
    squareWrapZone({ anchorParagraphId, top: 6, height: 4, left: 0, width: 180 }),
  ]);
  const options = {
    measurer: createFixedMeasurer(6, 12),
    geometry: { width: 180, height: 70, margin: { top: 0, bottom: 0, left: 0, right: 0 } },
    inlineDrawingLayout,
  };
  const layout = layoutSemanticDocument(source, 0, options);
  const moved = layout.pages[1]!.fragments.find(
    (f): f is ParagraphFragmentRecord => f.kind === 'paragraph'
  )!;
  expect(moved.lines[0]!.box.y).toBe(10);
});

test('one-shot pagination stores no lines that broke beside a float', () => {
  // A picture in every tenth run, all at one place of the sheet: each page has at least one.
  const runs = Array.from({ length: 40 }, () => `<w:r><w:t>${'body text '.repeat(10)}</w:t></w:r>`);
  const body = loadBody(p('').replace('<w:r><w:t></w:t></w:r>', runs.join('')));
  const anchorParagraphId = body.root.children[0]!.children[0]!.id;
  const { part } = underFloats(
    body,
    runs.map((_, index) =>
      squareWrapZone({
        anchorParagraphId,
        top: 60,
        height: 24,
        left: 0,
        width: 180,
        drawingNodeId: `float-${index}`,
      })
    )
  );
  const [document] = part.root.children as readonly OoxmlElement[];
  const [paragraph] = document!.children as readonly OoxmlElement[];
  const [properties, ...content] = paragraph!.children;
  const children = [
    properties!,
    ...runs.flatMap((_, index) => [content[index]!, content[runs.length + index]!]),
  ];
  const mixed = { ...document!, children: [{ ...paragraph!, children }] };
  const source = load(
    serializeOoxmlPart({ ...part, root: { ...part.root, children: [mixed] } } as OoxmlPart)
  );
  const base = createParagraphLayoutCache<readonly PendingLine[]>({ retainAcrossPasses: false });
  const stored: number[] = [];
  const cache = {
    ...base,
    set(key: string, value: readonly PendingLine[]) {
      base.set(key, value);
      stored.push(value.length);
    },
  };
  const layout = layoutSemanticDocument(source, 0, {
    measurer: createFixedMeasurer(6, 12),
    cache,
    geometry: { width: 180, height: 84, margin: { top: 0, bottom: 0, left: 0, right: 0 } },
    inlineDrawingLayout: layoutContext(source),
  });
  expect(layout.pages.length).toBeGreaterThan(10);
  // Every page of the text leaves the band free.
  for (const { fragments, anchoredDrawings = [] } of layout.pages.slice(0, -1)) {
    expect(anchoredDrawings.length).toBeGreaterThan(0);
    const [text] = fragments as readonly ParagraphFragmentRecord[];
    expect(Math.max(...text!.lines.map(({ box }) => box.y + box.height))).toBeLessThanOrEqual(60);
  }
  // The lines of the paragraph alone, once. Those of each page stay with the page.
  expect(stored.length).toBeLessThanOrEqual(1);
});
