// Footnotes whose mark the author wrote (`w:customMarkFollows`, CT_FtnEdnRef, ECMA-376 Part 1,
// 17.11.14): the text shows nothing where the reference stands, and the note stands on the page.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '../../../store/package/ooxml-tree.ts';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../store/package/note-properties.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../../semantic-layout.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 12);

function read(xml: string, name: string) {
  const result = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

const p = (runs: string) => `<w:p>${runs}</w:p>`;
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const cite = (id: number, mark?: string) =>
  mark
    ? `<w:r><w:footnoteReference w:id="${id}" w:customMarkFollows="1"/><w:t>${mark}</w:t></w:r>`
    : `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const cell = (content: string, position = '') =>
  `<w:tbl><w:tblPr>${position}<w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${content}</w:tc></w:tr></w:tbl>`;

/** The notes of each page, with their marks. */
function notesOf(body: string) {
  const footnotes = resolveFootnoteProperties(undefined, undefined);
  const endnotes = resolveEndnoteProperties(undefined, undefined);
  const note = (id: number) => `<w:footnote w:id="${id}">${p(text(`Note ${id}`))}</w:footnote>`;
  const { pages } = layoutSemanticDocument(
    read(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, '/word/document.xml'),
    1,
    {
      measurer,
      compatibilityMode: 15,
      geometry: { width: 300, height: 220, margin: { top: 20, bottom: 20, left: 20, right: 20 } },
      notes: {
        footnotesPart: read(
          `<w:footnotes xmlns:w="${W}">${[1, 2, 3].map(note).join('')}</w:footnotes>`,
          '/word/footnotes.xml'
        ),
        endnotesPart: null,
        documentFootnoteProps: footnotes,
        footnotePropsBySection: [footnotes],
        documentEndnoteProps: endnotes,
        endnotePropsBySection: [endnotes],
        compatibilityMode: 15,
        measurer,
        producer: 'own-mark-notes-test',
      },
    }
  );
  return pages.map(
    ({ footnotes: area }) => area?.notes.map(({ noteId, mark }) => [noteId, mark]) ?? []
  );
}

test('a paragraph shows its notes in the order of the text', () => {
  expect(notesOf(p(text('One') + cite(1) + cite(2, '*') + text('two') + cite(3)))).toEqual([
    [
      [1, '1'],
      [2, null],
      [3, '2'],
    ],
  ]);
});

test('the note stands on the page of the line that refers to it', () => {
  const lines = Array.from({ length: 20 }, (_, at) => p(text(`Line ${at}`))).join('');
  expect(notesOf(lines + p(text('Last') + cite(2, '*')))).toEqual([[], [[2, null]]]);
});

test('a cell of a table shows it, in the text and beside it', () => {
  const position =
    '<w:tblpPr w:vertAnchor="page" w:horzAnchor="margin" w:tblpX="1" w:tblpY="1000"/>';
  for (const place of ['', position])
    expect(notesOf(cell(p(text('Cell') + cite(1, '†') + cite(2)), place) + p(text('End')))).toEqual(
      [
        [
          [1, null],
          [2, '1'],
        ],
      ]
    );
});

test('the pages follow when the mark comes and goes', () => {
  expect(notesOf(p(text('One') + cite(1, 'a')))).toEqual([[[1, null]]]);
  expect(notesOf(p(text('One')))).toEqual([[]]);
});
