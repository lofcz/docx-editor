// A footnote that goes on over the pages: on a page of another width its lines break anew from the
// place where the page before ended it, and the lines of one field share one place.

import { expect, test } from 'bun:test';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../store/package/note-properties.ts';
import { readOoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../../semantic-layout.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 12);

function read(xml: string, name: string) {
  const result = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

const p = (runs: string, properties = '') => `<w:p><w:pPr>${properties}</w:pPr>${runs}</w:p>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const words = (count: number, name: string) =>
  Array.from({ length: count }, (_, at) => `${name}${at}`);
/** A section on pages of `width` points, 200 high, with margins of 20. */
const section = (width: number, columns = 1) =>
  `<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="${width * 20}" w:h="4000"/>` +
  '<w:pgMar w:top="400" w:bottom="400" w:left="400" w:right="400" w:header="0" w:footer="0"/>' +
  `<w:cols w:num="${columns}" w:space="200"/></w:sectPr>`;

/** The lines of the note on each page. */
function noteLines(body: string, note: string): string[][] {
  const footnotes = resolveFootnoteProperties(undefined, undefined);
  const endnotes = resolveEndnoteProperties(undefined, undefined);
  const { pages } = layoutSemanticDocument(
    read(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, '/word/document.xml'),
    1,
    {
      measurer,
      compatibilityMode: 15,
      notes: {
        footnotesPart: read(
          `<w:footnotes xmlns:w="${W}"><w:footnote w:id="1">${note}</w:footnote></w:footnotes>`,
          '/word/footnotes.xml'
        ),
        endnotesPart: null,
        documentFootnoteProps: footnotes,
        footnotePropsBySection: [footnotes, footnotes],
        documentEndnoteProps: endnotes,
        endnotePropsBySection: [endnotes, endnotes],
        compatibilityMode: 15,
        measurer,
        producer: 'notes-over-widths-test',
      },
    }
  );
  return pages.map(
    ({ footnotes: area, contentBox }) =>
      area?.notes.flatMap(({ fragments }) =>
        fragments.flatMap((block) =>
          block.kind === 'paragraph'
            ? block.lines.map(({ spans }) => {
                const last = spans[spans.length - 1]!;
                expect(last.box.x + last.box.width).toBeLessThanOrEqual(contentBox.width + 6.001);
                return spans.map((span) => span.text).join('');
              })
            : []
        )
      ) ?? []
  );
}

const cited = p(text('Cited') + '<w:r><w:footnoteReference w:id="1"/></w:r>');

for (const [first, second] of [
  [300, 200],
  [200, 300],
]) {
  test(`a note goes on from pages of ${first} to pages of ${second} points`, () => {
    const all = words(260, 'w');
    const lines = noteLines(
      cited + p(text('End'), section(first!)) + p(text('Next')) + section(second!),
      p(text(all.join(' '))) + p(text('last'))
    );
    expect(lines.filter((own) => own.length > 0).length).toBeGreaterThan(2);
    expect(lines.flat().join(' ').split(/ +/).filter(Boolean)).toEqual([...all, 'last']);
  });
}

test('the result of one field goes on over the pages', () => {
  const all = words(200, 'r');
  const field = `<w:fldSimple w:instr=" QUOTE x ">${text(all.join(' '))}</w:fldSimple>`;
  const lines = noteLines(cited + section(200), p(field) + p(text('last')));
  expect(lines.length).toBeGreaterThan(2);
  expect(lines.flat().join(' ').split(/ +/).filter(Boolean)).toEqual([...all, 'last']);
});
