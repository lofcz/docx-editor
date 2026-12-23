// Footnotes in sections with columns: a note that a later column cites takes room from all of them.

import { expect, test } from 'bun:test';
import { layoutSemanticDocument } from '../../index.ts';
import type { PageRecord } from '../../semantic-records.ts';
import { document } from './document-stories.ts';
import { storedPages } from './stored-pages.ts';

const stored = storedPages(import.meta.dir, 'columns-and-notes');

/**
 * Documents whose pages are not those of the engine before.
 * - 'opens': it left a line on a page without its footnote.
 * - 'fills': it left room that the text can use, often for a note that then stood elsewhere.
 * - 'keeps': it parted paragraphs that keep with the next one between two columns.
 * - 'sheet': a note of the section above on the same sheet asks for the space after a paragraph too.
 */
const DIFFERS: Readonly<Record<string, readonly number[]>> = {
  opens: [
    7, 20, 22, 23, 36, 41, 47, 49, 64, 72, 82, 95, 103, 105, 120, 122, 125, 126, 132, 133, 134, 135,
    136, 140, 145, 147, 149,
  ],
  fills: [3, 25, 35, 37, 50, 59, 61, 63, 68, 70, 77, 81, 94, 96, 101, 110, 130],
  keeps: [5, 6, 106, 112, 113],
  sheet: [26],
};
const reasonOf = (seed: number): string | undefined =>
  Object.keys(DIFFERS).find((reason) => DIFFERS[reason]!.includes(seed));

const citedOn = ({ fragments }: PageRecord): readonly string[] =>
  fragments.flatMap((part) =>
    part.kind === 'paragraph'
      ? part.lines.flatMap(({ spans }) =>
          spans.flatMap(({ noteNav }) =>
            noteNav?.scopeId.startsWith('footnote:') ? [noteNav.scopeId] : []
          )
        )
      : []
  );

test('notes and columns share a page, and every note is on the page of its line', () => {
  for (let seed = 1; seed <= 150; seed += 1) {
    const { part, options } = document(seed, {
      sections: true,
      columns: true,
      headers: true,
      notes: true,
    });
    const { pages } = layoutSemanticDocument(part, 1, options);
    for (const page of pages) {
      const { contentBox, footnotes, fragments } = page;
      const notes = footnotes?.notes ?? [];
      const opened = notes.filter((note) => !note.continuation).map(({ scopeId }) => scopeId);
      expect({ seed, opened }).toEqual({ seed, opened: [...citedOn(page)] });
      if (!footnotes) continue;
      const { box } = footnotes;
      expect(box.y + box.height).toBeLessThanOrEqual(contentBox.y + contentBox.height + 0.01);
      for (const { box: own, ...part } of fragments) {
        const after = part.kind === 'paragraph' ? part.spacing.after : 0;
        expect(contentBox.y + own.y + own.height - after).toBeLessThanOrEqual(box.y + 0.01);
      }
    }
    stored.expect(
      seed,
      pages.map(({ box, fragments, footnotes }) => ({
        body: fragments.map((own) => [
          own.id.replace(/^.*#0\.0\./s, '').replace(/#.*$/s, ''),
          own.kind === 'paragraph' ? [own.range.start, own.range.end] : null,
          own.box.x,
          own.box.y,
        ]),
        notes: footnotes?.notes.map((note) => [
          note.scopeId,
          note.continuation ?? false,
          note.box.y - box.y,
        ]),
      })),
      reasonOf(seed)
    );
  }
}, 120_000);
