// The notes of a page keep the larger of two spaces between them, as the paragraphs of the text do.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../store/package/note-properties.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../../index.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);

function load(xml: string, name: string) {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const spaced = (before: number, after: number, content: string) =>
  `<w:p><w:pPr><w:spacing w:before="${before * 20}" w:after="${after * 20}"/></w:pPr>${content}</w:p>`;
const TEXT = '<w:r><w:t>a note</w:t></w:r>';

/** The notes of a page with a reference to each. `separatorAfter`: the space below the rule. */
function notesOf(notes: readonly (readonly [before: number, after: number])[], separatorAfter = 0) {
  const references = notes.map((_, at) => `<w:r><w:footnoteReference w:id="${at + 1}"/></w:r>`);
  const document = load(
    `<w:document xmlns:w="${W}"><w:body><w:p>${references.join('')}</w:p></w:body></w:document>`,
    '/word/document.xml'
  );
  const footnotesPart = load(
    `<w:footnotes xmlns:w="${W}"><w:footnote w:type="separator" w:id="-1">${spaced(0, separatorAfter, '<w:r><w:separator/></w:r>')}</w:footnote>${notes
      .map(
        ([before, after], at) =>
          `<w:footnote w:id="${at + 1}">${spaced(before, after, TEXT)}</w:footnote>`
      )
      .join('')}</w:footnotes>`,
    '/word/footnotes.xml'
  );
  const [footnoteProps, endnoteProps] = [resolveFootnoteProperties(), resolveEndnoteProperties()];
  const { pages } = layoutSemanticDocument(document, 1, {
    measurer,
    compatibilityMode: 15,
    notes: {
      footnotesPart,
      endnotesPart: null,
      documentFootnoteProps: footnoteProps,
      documentEndnoteProps: endnoteProps,
      footnotePropsBySection: [footnoteProps],
      endnotePropsBySection: [endnoteProps],
      measurer,
      compatibilityMode: 15,
      producer: 'notes',
    },
  });
  const { separator, notes: placed, box } = pages[0]!.footnotes!;
  const lines = placed.map(({ box: note, fragments: [block] }) => {
    if (block?.kind !== 'paragraph') throw new Error('paragraph expected');
    const [line] = block.lines;
    return { top: note.y + line!.box.y, bottom: note.y + line!.box.y + line!.box.height };
  });
  return { ruleTop: separator!.box.y, lines, height: box.height, bottom: box.y + box.height };
}

test('between two notes stands the larger space, and below the separator too', () => {
  const plain = notesOf([
    [0, 0],
    [0, 0],
    [0, 0],
  ]);
  const { lines, ruleTop, height, bottom } = notesOf(
    [
      [6, 8],
      [5, 2],
      [9, 3],
    ],
    4
  );
  expect(lines[1]!.top - lines[0]!.bottom).toBeCloseTo(8, 6);
  expect(lines[2]!.top - lines[1]!.bottom).toBeCloseTo(9, 6);
  expect(bottom - lines[2]!.bottom).toBeCloseTo(3, 6);
  const rule = plain.lines[0]!.top - plain.ruleTop;
  expect(lines[0]!.top - ruleTop).toBeCloseTo(rule + 6, 6);
  expect(height).toBeCloseTo(plain.height + 6 + 8 + 9 + 3, 6);
});
