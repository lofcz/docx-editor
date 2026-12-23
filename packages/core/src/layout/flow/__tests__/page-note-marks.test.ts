// Note numbers that restart on every page, read from the citations of one page.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  enumerateDocumentSections,
  layoutSemanticDocument,
} from '../../index.ts';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../store/package/note-properties.ts';
import type { NotesLayoutInput } from '../../note-layout-input.ts';
import { blocksWithNoteMarks, type NoteMarks } from '../../note-mark-projection.ts';
import { buildPageRefHits, provisionalNoteMarks } from '../../note-marks.ts';
import { paragraphSectionIndexOf } from '../../note-paragraph-section-index.ts';
import { collectBodyNoteReferences } from '../../note-reference-visibility.ts';
import { noteReferenceSections } from '../../note-ref-hit.ts';
import type { BlockFragmentRecord } from '../../semantic-records.ts';
import { PageNoteMarks } from '../page-note-marks.ts';
import { randomFrom } from './toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);

function load(xml: string, name: string) {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

function pagesOf(seed: number) {
  const random = randomFrom(seed);
  let count = 0;
  const paragraph = (extra = ''): string => {
    let text = run('words of text '.repeat(1 + random(12)));
    if (random(3) > 0) {
      count += 1;
      const custom = random(8) === 0 ? ' w:customMarkFollows="1"' : '';
      text += `<w:r><w:footnoteReference w:id="${count}"${custom}/>${custom ? '<w:t>*</w:t>' : ''}</w:r>${run('after it')}`;
    }
    return `<w:p>${extra}${text}</w:p>`;
  };
  const size =
    '<w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="300" w:right="200" w:bottom="300" w:left="200" w:header="100" w:footer="100"/>';
  const blocks = Array.from({ length: 24 }, (_, at) => {
    if (at === 12) return paragraph(`<w:pPr><w:sectPr>${size}</w:sectPr></w:pPr>`);
    if (random(6) > 0) return paragraph();
    const row = (header: boolean) =>
      `<w:tr><w:trPr><w:cantSplit/>${header ? '<w:tblHeader/>' : ''}</w:trPr><w:tc><w:tcPr/>${paragraph()}</w:tc><w:tc><w:tcPr/>${paragraph()}</w:tc></w:tr>`;
    return `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2700"/><w:gridCol w:w="2700"/></w:tblGrid>${row(true)}${row(false)}${row(false)}</w:tbl>`;
  });
  const document = load(
    `<w:document xmlns:w="${W}"><w:body>${blocks.join('')}<w:sectPr>${size}</w:sectPr></w:body></w:document>`,
    '/word/document.xml'
  );
  const notes = Array.from(
    { length: count },
    (_, at) =>
      `<w:footnote w:id="${at + 1}"><w:p><w:r><w:footnoteRef/></w:r>${run('a note')}</w:p></w:footnote>`
  );
  const footnotesPart = load(
    `<w:footnotes xmlns:w="${W}">${notes.join('')}</w:footnotes>`,
    '/word/footnotes.xml'
  );
  const byPage = resolveFootnoteProperties({ numStart: 9, numRestart: 'eachPage' });
  const other = resolveFootnoteProperties(
    seed % 2 ? { numRestart: 'eachSect' } : { numRestart: 'eachPage', numFmt: 'lowerRoman' }
  );
  const endnotes = resolveEndnoteProperties();
  const input: NotesLayoutInput = {
    footnotesPart,
    endnotesPart: null,
    documentFootnoteProps: byPage,
    documentEndnoteProps: endnotes,
    footnotePropsBySection: [byPage, other],
    endnotePropsBySection: [endnotes, endnotes],
    measurer,
    compatibilityMode: 15,
    producer: 'notes',
  };
  const { pages } = layoutSemanticDocument(document, 1, {
    measurer,
    compatibilityMode: 15,
    notes: input,
  });
  const sections = paragraphSectionIndexOf(
    document,
    enumerateDocumentSections(document),
    'all-markup',
    undefined
  );
  const hits = buildPageRefHits(collectBodyNoteReferences(document, 'all-markup'), sections);
  return { pages, hits, input };
}

/** The notes that the text of a page refers to with a number, in order, without repeated rows. */
const citedIn = (blocks: readonly BlockFragmentRecord[]): readonly string[] =>
  blocks.flatMap((block): readonly string[] =>
    block.kind === 'table'
      ? block.rows
          .filter(({ isHeaderRepeat }) => !isHeaderRepeat)
          .flatMap(({ cells }) => cells.flatMap((cell) => citedIn(cell.blocks)))
      : block.lines.flatMap(({ spans }) => spans.flatMap(({ noteNav }) => noteNav?.scopeId ?? []))
  );
const ROMAN = 'i ii iii iv v vi vii viii ix x xi xii xiii xiv xv'.split(' ');

test('numbers restart on every page, in the text and in front of each note', () => {
  let cited = 0;
  let waited = 0;
  for (let seed = 1; seed <= 12; seed += 1) {
    const { pages, hits, input } = pagesOf(seed);
    const before = provisionalNoteMarks(hits, input).marks;
    const marks = PageNoteMarks.of(hits, input)!;
    const sections = noteReferenceSections(hits);
    const known = new Map<string, string | null>();
    for (const { fragments, footnotes } of pages) {
      const unread = blocksWithNoteMarks(fragments, before);
      const notes = (footnotes?.notes ?? []).map(({ scopeId }) => scopeId);
      const onPage: NoteMarks = marks.on(unread, notes, known);
      // The first section counts from 9 on every page. The second one, in even stories, from i.
      for (const [at, note] of citedIn(fragments).entries()) {
        const inFirst = sections.get(note) === 0;
        if (inFirst || seed % 2 === 0)
          expect(onPage.get(note)).toBe(inFirst ? String(9 + at) : ROMAN[at]!);
        else expect(onPage.has(note)).toBe(false);
        cited += 1;
      }
      for (const [note, mark] of onPage)
        if (!citedIn(fragments).includes(note)) expect(known.get(note)).toBe(mark);
      for (const [note, mark] of onPage) known.set(note, mark);
      expect(blocksWithNoteMarks(unread, onPage)).toEqual(fragments);
      for (const { fragments: own, scopeId, mark, continuation } of footnotes?.notes ?? []) {
        if (continuation || (seed % 2 === 1 && sections.get(scopeId) === 1)) continue;
        expect(onPage.get(scopeId) ?? null).toBe(mark);
        // The number is the one of the reference, also when the note waited for this page.
        if (!citedIn(fragments).includes(scopeId)) waited += 1;
        expect(blocksWithNoteMarks(blocksWithNoteMarks(own, before), onPage)).toEqual(own);
      }
    }
  }
  expect(cited).toBeGreaterThan(80);
  expect(waited).toBeGreaterThan(0);
}, 60_000);

test('a document whose numbers go on has no numbers by page', () => {
  const { hits, input } = pagesOf(1);
  const documentFootnoteProps = resolveFootnoteProperties();
  expect(
    PageNoteMarks.of(hits, { ...input, footnotePropsBySection: [documentFootnoteProps] })
  ).toBeNull();
});
