// Several references to one note (CT_FtnEdnRef, ECMA-376 Part 1, 17.11.14): each has a number, and
// each shows the note once.

import { expect, test } from 'bun:test';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../store/package/note-properties.ts';
import { readOoxmlPart, type OoxmlPart } from '../../../store/package/ooxml-tree.ts';
import { sharingNodes } from '../../__tests__/shared-nodes.ts';
import { createFixedMeasurer, createLayoutSession, layoutSemanticDocument } from '../../index.ts';
import type { BlockFragmentRecord, NoteAreaRecord } from '../../semantic-records.ts';

type Kind = 'footnote' | 'endnote';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 12);

function read(xml: string, name: string): OoxmlPart {
  const result = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

const p = (runs: string) => `<w:p>${runs}</w:p>`;
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const cite = (kind: Kind, id: number, mark = '') =>
  `<w:r><w:${kind}Reference w:id="${id}"${mark && ' w:customMarkFollows="1"'}/>${mark && `<w:t>${mark}</w:t>`}</w:r>`;
const cell = (content: string) =>
  `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${content}</w:tc></w:tr></w:tbl>`;
const document = (body: string) =>
  read(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, '/word/document.xml');
const notesPart = (kind: Kind) =>
  read(
    `<w:${kind}s xmlns:w="${W}">${[1, 2].map((id) => `<w:${kind} w:id="${id}">${p(`<w:r><w:${kind}Ref/></w:r>${text(`Note ${id}`)}`)}</w:${kind}>`).join('')}</w:${kind}s>`,
    `/word/${kind}s.xml`
  );
const parts = { footnotesPart: notesPart('footnote'), endnotesPart: notesPart('endnote') };

const linesOf = (blocks: readonly BlockFragmentRecord[]): string =>
  blocks
    .flatMap((block): string[] =>
      block.kind === 'table'
        ? block.rows.flatMap(({ cells }) => cells.map((own) => linesOf(own.blocks)))
        : block.lines.map(({ spans }) => spans.map((span) => span.text).join(''))
    )
    .join('|');
const areaOf = (area: NoteAreaRecord | undefined) =>
  (area?.notes ?? []).map(({ noteId, mark, fragments }) => [noteId, mark, linesOf(fragments)]);

function pagesOf(
  part: OoxmlPart,
  { session = createLayoutSession(), restart = 'continuous' as 'continuous' | 'eachPage' } = {}
) {
  const footnotes = resolveFootnoteProperties({ numRestart: restart } as never, undefined);
  const endnotes = resolveEndnoteProperties(undefined, undefined);
  const { pages } = layoutSemanticDocument(part, 1, {
    measurer,
    session,
    compatibilityMode: 15,
    geometry: { width: 300, height: 160, margin: { top: 20, bottom: 20, left: 20, right: 20 } },
    notes: {
      ...parts,
      documentFootnoteProps: footnotes,
      footnotePropsBySection: [footnotes],
      documentEndnoteProps: endnotes,
      endnotePropsBySection: [endnotes],
      compatibilityMode: 15,
      measurer,
      producer: 'repeated-notes-test',
    },
  });
  return pages.map(({ fragments, footnotes: below, endnotes: end }) => ({
    text: linesOf(fragments),
    notes: [...areaOf(below), ...areaOf(end)],
  }));
}

test('each reference to an endnote has its number and its note', () => {
  const [page] = pagesOf(
    document(
      p(text('a') + cite('endnote', 1) + text('b') + cite('endnote', 2)) +
        cell(p(text('c') + cite('endnote', 1))) +
        p(text('d') + cite('endnote', 1))
    )
  );
  expect(page).toEqual({
    text: 'aibii|ciii|div',
    notes: [
      [1, 'i', 'iNote 1'],
      [2, 'ii', 'iiNote 2'],
      [1, 'iii', 'iiiNote 1'],
      [1, 'iv', 'ivNote 1'],
    ],
  });
});

test('each reference to a footnote has them too, on its page', () => {
  const pages = pagesOf(
    document(
      p(text('a') + cite('footnote', 1) + cite('footnote', 1)) +
        p('<w:r><w:br w:type="page"/></w:r>') +
        cell(p(text('b') + cite('footnote', 1)))
    )
  );
  expect(pages.map(({ notes }) => notes)).toEqual([
    [
      [1, '1', '1Note 1'],
      [1, '2', '2Note 1'],
    ],
    [[1, '3', '3Note 1']],
  ]);
  expect(pages[0]!.text).toStartWith('a12');
});

test('numbers that restart on a page do so for repeated references', () => {
  const twice = p(text('a') + cite('footnote', 1) + cite('footnote', 1));
  const pages = pagesOf(document(twice + p('<w:r><w:br w:type="page"/></w:r>') + twice), {
    restart: 'eachPage',
  });
  for (const { notes } of pages)
    expect(notes).toEqual([
      [1, '1', '1Note 1'],
      [1, '2', '2Note 1'],
    ]);
});

test('a reference with a mark of its own gives its note no number', () => {
  const [page] = pagesOf(
    document(p(text('a') + cite('footnote', 1) + cite('footnote', 1, '*') + cite('footnote', 2)))
  );
  expect(page!.text).toBe('a1*2');
  expect(page!.notes.map(([id, mark]) => [id, mark])).toEqual([
    [1, '1'],
    [1, null],
    [2, '2'],
  ]);
});

test('a reference that comes or goes numbers the others again', () => {
  const session = createLayoutSession();
  const lines = (count: number, own: string) =>
    Array.from({ length: count }, (_, at) => p(text(`${own}${at}`))).join('');
  const body = (extra: string) =>
    p(text('a') + cite('endnote', 1)) + lines(12, 'x') + extra + p(text('b') + cite('endnote', 1));
  let part = document(body(''));
  for (const extra of ['', p(text('c') + cite('endnote', 1)), '']) {
    part = sharingNodes(part, document(body(extra)));
    expect(pagesOf(part, { session })).toEqual(pagesOf(part));
  }
});
