// One pass can bring changes that stand far from each other. Only their pages are filled again.

import { expect, setDefaultTimeout, test } from 'bun:test';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../index.ts';
import type { NotesLayoutInput } from '../../note-layout-input.ts';
import { document, shown } from './document-stories.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(120_000);

/** The notes input of another version: the same content, read from the document again. */
const readAgain = (notes: NotesLayoutInput): NotesLayoutInput => ({
  ...notes,
  documentFootnoteProps: { ...notes.documentFootnoteProps },
  documentEndnoteProps: { ...notes.documentEndnoteProps },
  footnotePropsBySection: notes.footnotePropsBySection.map((props) => ({ ...props })),
  endnotePropsBySection: notes.endnotePropsBySection.map((props) => ({ ...props })),
});

function edited(part: OoxmlPart, at: number, way: number): OoxmlPart {
  const body = part.root.children[0]!;
  if (body.kind === 'textValue') throw new Error('no body');
  const paragraphs = body.children.filter(({ kind }) => kind === 'paragraph');
  const [first, second] = [paragraphs[at]!.id, paragraphs[at + 1]!.id];
  const result = applyTreeOp(
    part,
    way === 0
      ? { op: 'splitParagraph', paragraphId: first, offset: 0 }
      : way === 1
        ? { op: 'joinParagraphs', firstId: first, secondId: second }
        : { op: 'insertText', paragraphId: first, offset: 0, text: 'some more words ' }
  );
  return result.ok ? result.part : part;
}

test('changes at two places leave the pages between them, and before the endnotes, as they are', () => {
  let [filled, pagesOfAll] = [0, 0];
  for (let seed = 1; seed <= 6; seed += 1) {
    const { part: first, options } = document(seed, { notes: true }, 12);
    const random = randomFrom(seed + 40);
    const session = createLayoutSession();
    const count = first.root.children[0]!;
    const paragraphs = count.kind === 'textValue' ? 0 : count.children.length - 2;
    let part = first;
    layoutSemanticDocument(part, 1, { ...options, session });
    for (let revision = 2; revision <= 9; revision += 1) {
      const near = random(Math.floor(paragraphs / 4));
      part = edited(part, near, random(3));
      part = edited(part, paragraphs - 12 - random(Math.floor(paragraphs / 4)), random(3));
      const own = {
        ...options,
        ...('notes' in options ? { notes: readAgain(options.notes!) } : {}),
      };
      const layout = layoutSemanticDocument(part, revision, { ...own, session });
      filled += session.story!.flow.filled;
      pagesOfAll += layout.pages.length;
      expect({ seed, revision, pages: shown(layout) }).toEqual({
        seed,
        revision,
        pages: shown(layoutSemanticDocument(part, revision, options)),
      });
    }
  }
  expect(filled).toBeLessThan(pagesOfAll * 0.3);
});
