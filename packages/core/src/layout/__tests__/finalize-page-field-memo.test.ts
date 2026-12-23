// The numbers of page fields: in the body, projected per page record and page count, and in a
// header or footer, laid out with the numbers of its page.
//
// Contract under test:
//   1. A memo hit returns the identical finalized record, and finalize over its own output is
//      identity per page.
//   2. The page count is part of the key: the same page records under a different total must
//      re-project, and flipping back must re-project again.
//   3. An edit that changes the page count updates every header and footer, one that does not
//      keeps the pages, and each footer is laid out once.

import { describe, expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
  type PageFurniture,
  type SemanticLayout,
} from '../index.ts';
import { finalizePageFieldProjection } from '../field-projection.ts';
import { layoutHeaderFooterStory } from '../hf-layout.ts';
import { paragraphFragmentsOf } from '../semantic-records.ts';
import { sharingNodes } from './shared-nodes.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);
/** Section content width in points: 6000 − 200 − 200 twips. */
const CONTENT_WIDTH = 280;

/** Tight page geometry so a handful of one-line paragraphs already spills across pages. */
const tightSectPr =
  `<w:sectPr><w:pgSz w:w="6000" w:h="2400"/>` +
  `<w:pgMar w:top="200" w:right="200" w:bottom="200" w:left="200" w:header="100" w:footer="100"/>` +
  `</w:sectPr>`;

function partOf(body: string): OoxmlPart {
  const result = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

const filler = (count: number, tag = 'f') =>
  Array.from({ length: count }, (_, i) => `<w:p><w:r><w:t>${tag} ${i}</w:t></w:r></w:p>`).join('');

/** Footer part carrying both PAGE and NUMPAGES. */
function footerPart(): OoxmlPart {
  const field = (instr: string) =>
    `<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>${instr}</w:instrText>` +
    `<w:fldChar w:fldCharType="separate"/><w:t>0</w:t><w:fldChar w:fldCharType="end"/></w:r>`;
  const result = readOoxmlPart(
    `<w:ftr xmlns:w="${W}"><w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r>${field('PAGE')}` +
      `<w:r><w:t xml:space="preserve"> of </w:t></w:r>${field('NUMPAGES')}</w:p></w:ftr>`,
    { name: '/word/footer1.xml', contentType: 'app/xml' }
  );
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

function footerText(layout: SemanticLayout, pageIndex: number): string {
  const story = layout.pages[pageIndex]!.footer;
  if (!story) return '';
  return story.fragments
    .flatMap((fragment) =>
      fragment.kind === 'paragraph'
        ? fragment.lines.flatMap((line) => line.spans.map((span) => span.text))
        : []
    )
    .join('');
}

const lay = (part: OoxmlPart, revision: number, session?: ReturnType<typeof createLayoutSession>) =>
  layoutSemanticDocument(part, revision, {
    measurer,
    producer: 'test',
    ...(session ? { session } : {}),
  });

describe('finalizePageFieldProjection memo', () => {
  /** A page of the body flow, before its fields show the count of the document. */
  const counted = () => {
    const field =
      '<w:p><w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>0</w:t></w:r></w:fldSimple></w:p>';
    const page = lay(partOf(field + tightSectPr), 1).pages[0]!;
    const layoutOf = (count: number): SemanticLayout => ({
      revision: 1,
      displayMode: 'proposed',
      controlContextToken: 'metadata-sentinel',
      pages: Array.from({ length: count }, (_, index) => pages[index]!),
    });
    const pages = Array.from({ length: 12 }, (_, index) => ({ ...page, index }));
    return layoutOf;
  };
  const shown = (layout: SemanticLayout): string =>
    paragraphFragmentsOf(layout.pages[0]!)[0]!
      .lines[0]!.spans.map(({ text }) => text)
      .join('');

  test('a second finalize returns the identical pages, and its own output stays', () => {
    const layoutOf = counted();
    const first = finalizePageFieldProjection(layoutOf(3));
    expect(shown(first)).toBe('3');
    expect(first.displayMode).toBe('proposed');
    expect(first.controlContextToken).toBe('metadata-sentinel');
    const second = finalizePageFieldProjection(layoutOf(3));
    first.pages.forEach((page, index) => expect(second.pages[index]).toBe(page));
    expect(finalizePageFieldProjection(first).pages).toEqual(first.pages);
  });

  test('the same page records under a different page count re-project, both ways', () => {
    const layoutOf = counted();
    for (const count of [3, 12, 3]) {
      expect(shown(finalizePageFieldProjection(layoutOf(count)))).toBe(String(count));
    }
  });
});

describe('page numbers of headers and footers after an edit', () => {
  test('lays each footer out once for the pages of an edit', () => {
    const real = layoutHeaderFooterStory(footerPart(), CONTENT_WIDTH, measurer, 'test');
    let laid = 0;
    const story = {
      ...real,
      withPageContext: (context: Parameters<typeof real.withPageContext>[0]) => {
        laid += 1;
        return real.withPageContext(context);
      },
    };
    const session = createLayoutSession();
    const options = {
      measurer,
      session,
      furniture: {
        titlePage: false,
        evenAndOddHeaders: false,
        headers: new Map(),
        footers: new Map([['default' as const, story]]),
      },
    };
    const part = partOf(filler(300) + tightSectPr);
    layoutSemanticDocument(part, 1, options);
    laid = 0;
    const same = layoutSemanticDocument(
      sharingNodes(part, partOf(filler(300).replace('f 150<', 'g 150<') + tightSectPr)),
      2,
      options
    );
    expect(laid).toBeLessThanOrEqual(2);
    laid = 0;
    const grown = layoutSemanticDocument(partOf(filler(340) + tightSectPr), 3, options);
    expect(grown.pages.length).toBeGreaterThan(same.pages.length);
    // One footer per page, and the first pages of the pass that count the document.
    expect(laid).toBeLessThanOrEqual(grown.pages.length + 10);
  });

  test('through the pipeline: a page-count edit updates NUMPAGES on an unchanged sheet', () => {
    // Two sections, because that is the path where reused sheets still carry projectors at
    // finalize time: the multi-section publish re-finalizes every pass, so a memo entry taken
    // under the old total is what would serve the stale value here. (A single-section resume
    // reuses already-finalized records, whose retained projectors the next describe covers.)
    const furniture: PageFurniture = {
      titlePage: false,
      evenAndOddHeaders: false,
      headers: new Map(),
      footers: new Map([
        ['default', layoutHeaderFooterStory(footerPart(), CONTENT_WIDTH, measurer, 'test')],
      ]),
    };
    const session = createLayoutSession();
    const build = (tail: number) =>
      partOf(
        filler(12, 's0') +
          `<w:p><w:pPr>${tightSectPr}</w:pPr><w:r><w:t>s0 end</w:t></w:r></w:p>` +
          filler(tail, 's1') +
          tightSectPr
      );
    const options = { measurer, session, sectionFurniture: [furniture, furniture] };

    const first = layoutSemanticDocument(build(6), 1, options);
    const firstTotal = first.pages.length;
    expect(firstTotal).toBeGreaterThan(2);
    expect(footerText(first, 0)).toBe(`Page 1 of ${firstTotal}`);

    // Grow section 1: section 0's sheets are untouched, so a memo that ignored the page count
    // would keep serving the stale total on them.
    const grown = build(26);
    const second = layoutSemanticDocument(grown, 2, options);
    expect(second.pages.length).toBeGreaterThan(firstTotal);
    expect(footerText(second, 0)).toBe(`Page 1 of ${second.pages.length}`);

    // A count-stable pass returns the previous pages by identity — the memo hit path.
    const third = layoutSemanticDocument(grown, 3, options);
    expect(third.pages.length).toBe(second.pages.length);
    third.pages.forEach((page, index) => expect(page).toBe(second.pages[index]!));
    expect(footerText(third, 0)).toBe(`Page 1 of ${third.pages.length}`);
  });

  test('a reused sheet updates NUMPAGES when the page count moves, and holds identity when it does not', () => {
    // Single section, one session. The first pass finalizes and STRIPS every footer's
    // projector; a later pass reuses the finished sheets whole. Without the retained
    // projector, the reused footer kept the first pass's `of Y` text forever.
    const furniture: PageFurniture = {
      titlePage: false,
      evenAndOddHeaders: false,
      headers: new Map(),
      footers: new Map([
        ['default', layoutHeaderFooterStory(footerPart(), CONTENT_WIDTH, measurer, 'test')],
      ]),
    };
    const session = createLayoutSession();
    const build = (count: number) => partOf(filler(count) + tightSectPr);
    const options = { measurer, producer: 'test', session, furniture };

    const part = build(18);
    const first = layoutSemanticDocument(part, 1, options);
    const firstTotal = first.pages.length;
    expect(firstTotal).toBeGreaterThan(2);
    expect(footerText(first, 0)).toBe(`Page 1 of ${firstTotal}`);

    // Grow the tail: page 1's flow is untouched, so the resume path carries its finished
    // sheet over by reference — the reuse under suspicion.
    const grown = sharingNodes(part, build(40));
    const second = layoutSemanticDocument(grown, 2, options);
    const secondTotal = second.pages.length;
    expect(secondTotal).toBeGreaterThan(firstTotal);
    expect(session.stats.reusedPages).toBeGreaterThan(0);
    expect(footerText(second, 0)).toBe(`Page 1 of ${secondTotal}`);
    expect(footerText(second, secondTotal - 1)).toBe(`Page ${secondTotal} of ${secondTotal}`);

    // A no-change pass keeps every sheet by identity: the retained projection context still
    // holds, so re-finalize must not mint fresh footers.
    const third = layoutSemanticDocument(grown, 3, options);
    expect(third.pages.length).toBe(secondTotal);
    third.pages.forEach((page, index) => expect(page).toBe(second.pages[index]!));

    // Shrink back: the same reused sheets re-project down as well.
    const fourth = layoutSemanticDocument(build(18), 4, options);
    expect(fourth.pages.length).toBe(firstTotal);
    expect(footerText(fourth, 0)).toBe(`Page 1 of ${firstTotal}`);
  });
});
