// All lines of a field's result stand at the one offset of the field, so a page that goes on in
// the result has to know how many of them are above (`FlowPlace.skipped`).

import { expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../../store/store/tree-ops.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
  type SemanticLayout,
} from '../../../index.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const margin = { top: 10, right: 10, bottom: 10, left: 10 };
const options = {
  measurer: createFixedMeasurer(6, 14),
  // Room for twelve lines of 12.7 points.
  geometry: { width: 300, height: 180, margin },
};

const text = (content: string): string => `<w:p><w:r><w:t>${content}</w:t></w:r></w:p>`;
const lines = (count: number): string =>
  Array.from({ length: count }, (_, at) => `<w:t>line ${at + 1}</w:t>`).join('<w:br/>');
/** A paragraph whose field shows `count` lines, with text around it. */
const simple = (count: number, before = '', after = ''): string =>
  `<w:p><w:r><w:t xml:space="preserve">${before}</w:t></w:r><w:fldSimple w:instr="QUOTE x"><w:r>${lines(count)}</w:r></w:fldSimple><w:r><w:t xml:space="preserve">${after}</w:t></w:r></w:p>`;
const complex = (count: number): string =>
  `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>${lines(count)}</w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;

function load(body: string): OoxmlPart {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

/** The text of every line, by page. */
const shown = ({ pages }: SemanticLayout): string[][] =>
  pages.map(({ fragments }) =>
    fragments.flatMap((fragment) =>
      fragment.kind === 'paragraph'
        ? fragment.lines.map(({ spans }) =>
            spans
              .map((span) => span.text)
              .join('')
              .trim()
          )
        : []
    )
  );
const pagesOf = (body: string): string[][] => shown(layoutSemanticDocument(load(body), 1, options));
const numbered = (from: number, to: number): string[] =>
  Array.from({ length: to - from + 1 }, (_, at) => `line ${from + at}`);

for (const [name, field] of [
  ['a simple field', simple],
  ['a complex field', complex],
] as const) {
  test(`${name} goes on over the pages`, () => {
    expect(pagesOf(field(20))).toEqual([numbered(1, 12), numbered(13, 20)]);
    expect(pagesOf(field(30))).toEqual([numbered(1, 12), numbered(13, 24), numbered(25, 30)]);
  });

  test(`${name} fills the rest of a page that holds text`, () => {
    const above = Array.from({ length: 8 }, (_, at) => `above ${at}`);
    expect(pagesOf(above.map(text).join('') + field(8))).toEqual([
      [...above, ...numbered(1, 4)],
      numbered(5, 8),
    ]);
  });
}

test('text before and after the field stands on its lines', () => {
  expect(pagesOf(simple(13, 'before ', ' after') + text('next'))).toEqual([
    ['before line 1', ...numbered(2, 11)],
    ['line 12', 'line 13 after', 'next'],
  ]);
});

test('an edit above moves the lines of the field from page to page', () => {
  const session = createLayoutSession();
  let part = load(Array.from({ length: 5 }, (_, at) => text(`above ${at}`)).join('') + simple(26));
  layoutSemanticDocument(part, 1, { ...options, session });
  for (let revision = 2; revision < 14; revision += 1) {
    const body = part.root.children[0]!;
    if (body.kind === 'textValue') throw new Error('no body');
    const [first, second] = body.children;
    const result = applyTreeOp(
      part,
      revision % 3 === 0
        ? { op: 'joinParagraphs', firstId: first!.id, secondId: second!.id }
        : { op: 'splitParagraph', paragraphId: first!.id, offset: 2 }
    );
    if (!result.ok) throw new Error(result.reason);
    ({ part } = result);
    const layout = layoutSemanticDocument(part, revision, { ...options, session });
    expect(shown(layout)).toEqual(shown(layoutSemanticDocument(part, revision, options)));
    expect(
      shown(layout)
        .flat()
        .filter((line) => line.startsWith('line'))
    ).toEqual(numbered(1, 26));
  }
});
