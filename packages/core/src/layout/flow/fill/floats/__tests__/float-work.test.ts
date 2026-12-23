// An edit in a document with pictures, frames and tables fills the pages around it, however long
// the document is.

import { expect, test } from 'bun:test';
import { layoutContext } from '../../../../__tests__/anchored-drawing-test-fixtures.ts';
import { applyTreeOp } from '../../../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../../../index.ts';
import { paragraph, picture, words } from './float-stories.ts';
import { document } from './frame-stories.ts';

const cell = (content: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr>${content}</w:tc>`;

/** About two pages: a heading with a picture below it, a frame, and a table with a picture. */
function part(at: number): string {
  const drawing = (id: number) =>
    picture(at * 2 + id, { wrap: 'square', from: 'paragraph', x: 0, y: 6, width: 60, height: 40 });
  return (
    paragraph(words(2), '<w:keepNext/>') +
    paragraph(drawing(1) + words(12)) +
    paragraph(words(2), '<w:framePr w:w="1400" w:wrap="around" w:vAnchor="text" w:y="1"/>') +
    paragraph(words(14)) +
    '<w:tbl><w:tblPr><w:tblW w:w="5200" w:type="dxa"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2600"/><w:gridCol w:w="2600"/></w:tblGrid><w:tr>' +
    `${cell(paragraph(drawing(2) + words(4)))}${cell(paragraph(words(6)))}</w:tr></w:tbl>` +
    paragraph(words(9), '<w:pageBreakBefore/>')
  );
}

function filledAfterKey(parts: number): { pages: number; filled: number } {
  const body = Array.from({ length: parts }, (_, at) => part(at)).join('');
  const { part: before, options } = document(body, 15);
  const session = createLayoutSession();
  layoutSemanticDocument(before, 1, { ...options, session });
  const blocks = before.root.children[0]!;
  if (blocks.kind === 'textValue') throw new Error('no body');
  const middle = blocks.children.filter(({ kind }) => kind === 'paragraph')[
    Math.floor(parts / 2) * 5 + 1
  ]!;
  const edit = applyTreeOp(before, {
    op: 'insertText',
    paragraphId: middle.id,
    offset: 1,
    text: 'x',
  });
  if (!edit.ok) throw new Error('no edit');
  const inlineDrawingLayout = layoutContext(edit.part);
  const { pages } = layoutSemanticDocument(edit.part, 2, {
    ...options,
    inlineDrawingLayout,
    session,
  });
  return { pages: pages.length, filled: session.story!.flow.filled };
}

test('a key fills as many pages in a long document as in a short one', () => {
  const [short, long] = [filledAfterKey(10), filledAfterKey(100)];
  expect(long.pages).toBeGreaterThan(short.pages * 8);
  expect(short.filled).toBeLessThanOrEqual(3);
  expect(long.filled).toBe(short.filled);
}, 60_000);
