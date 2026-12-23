import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { measuredParagraphTestRecorder } from '../../layout/paragraph-break-request.ts';
import type { SemanticLayout } from '../../layout/semantic-records.ts';
import { mountPaginatedSurface, type PaginatedSurface } from '../paginated-surface.ts';
import { completeProgressiveOpen, progressiveOpenPending } from '../surface-progressive-open.ts';
import { noteDoc } from './note-surface-fixture.ts';
import { docx, paragraph } from './paginated-surface-fixtures.ts';

// An opening shows the pages that fill the view. The first pass then stops, and the slices of the
// opening take it up where it stopped.

const PARAGRAPHS = 160;
const lines = Array.from({ length: PARAGRAPHS }, (_, at) =>
  paragraph(`Line ${at} ${'of the lesson '.repeat(40)}`)
);

/** The same text with a footnote (CT_FtnEdnRef, ECMA-376 Part 1 §17.11.14) in each paragraph. */
function withNotes(): Uint8Array {
  const parts = unzipSync(noteDoc('A note of some length. '.repeat(12), PARAGRAPHS));
  const cited = lines.map((line, at) =>
    line.replace('</w:p>', `<w:r><w:footnoteReference w:id="${at + 1}"/></w:r></w:p>`)
  );
  parts['word/document.xml'] = strToU8(
    strFromU8(parts['word/document.xml']!).replace(
      /<w:body>.*<w:sectPr\/>/,
      () => `<w:body>${cited.join('')}<w:sectPr/>`
    )
  );
  return zipSync(parts);
}

function mount(bytes: Uint8Array, viewHeight: number, progressiveOpen = true): PaginatedSurface {
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  Object.defineProperty(scroller, 'clientHeight', { value: viewHeight });
  const container = scroller.appendChild(document.createElement('div'));
  document.body.append(scroller);
  const mounted = mountPaginatedSurface(container, bytes, {
    progressiveOpen,
  } as Parameters<typeof mountPaginatedSurface>[2]);
  if (!mounted.ok) throw new Error(mounted.reason);
  return mounted.surface;
}

const blocksOf = (layout: SemanticLayout) =>
  layout.pages.map(({ fragments, box, footnotes }) => JSON.stringify([box, fragments, footnotes]));

test.each([
  ['a view of half a page', docx(lines.join('')), 500, 1],
  ['a view of one and a half pages', docx(lines.join('')), 1600, 2],
  ['a view of half a page with footnotes', withNotes(), 500, 1],
  ['a view of one and a half pages with footnotes', withNotes(), 1600, 2],
])(
  '%s shows the pages that fill it before the later ones are filled',
  (_, bytes, height, count) => {
    const recorder = measuredParagraphTestRecorder();
    try {
      const surface = mount(bytes, height);
      const shown = surface.layout();
      expect(progressiveOpenPending(surface)).toBe(true);
      expect(shown.pages).toHaveLength(count);
      // The lines of these pages and of the one that the pass stopped on.
      const perPage = shown.pages[0]!.fragments.length;
      const bodyLines = new Set(
        recorder.paragraphIds.filter((id) => id.startsWith('/word/document'))
      );
      expect(bodyLines.size).toBeLessThanOrEqual((count + 1) * perPage + 1);

      expect(completeProgressiveOpen(surface)).toBe(true);
      const whole = blocksOf(surface.layout());
      expect(whole.slice(0, count)).toEqual(blocksOf(shown));
      const plain = mount(bytes, height, false);
      plain.flushPendingInput();
      expect(whole).toEqual(blocksOf(plain.layout()));
      plain.destroy();
      surface.destroy();
    } finally {
      recorder.dispose();
      document.body.replaceChildren();
    }
  }
);
