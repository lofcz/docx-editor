// Edits, undo and passes that are dropped halfway, in documents with pictures, frames and tables:
// the pages are those of a fresh layout.

import { expect, test } from 'bun:test';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { layoutContext } from '../../../../__tests__/anchored-drawing-test-fixtures.ts';
import { applyTreeOp } from '../../../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../../../index.ts';
import { layoutSemanticDocumentSteps } from '../../../../semantic-layout.ts';
import type { SemanticLayout } from '../../../../semantic-records.ts';
import { shown } from '../../../__tests__/document-stories.ts';
import { randomFrom } from '../../../__tests__/toy-story.ts';
import { document, randomBody, type Wanted } from './frame-stories.ts';

type Random = ReturnType<typeof randomFrom>;

/**
 * The pages, with the frames of each numbered from 0. A frame names its place in the story only to
 * be put in order with the others of its page, and a page that is kept keeps the numbers it had.
 */
function pagesOf({ pages, ...layout }: SemanticLayout): unknown {
  return shown({
    ...layout,
    pages: pages.map((page) => {
      const orders = page.fragments.flatMap((fragment) =>
        fragment.kind === 'paragraph' ? (fragment.positionedFrame?.sourceOrder ?? []) : []
      );
      const ranks = [...new Set(orders)].sort((left, right) => left - right);
      const fragments = page.fragments.map((fragment) => {
        const frame = fragment.kind === 'paragraph' ? fragment.positionedFrame : undefined;
        if (!frame) return fragment;
        const sourceOrder = ranks.indexOf(frame.sourceOrder);
        return { ...fragment, positionedFrame: { ...frame, sourceOrder } };
      });
      return { ...page, fragments };
    }),
  } as SemanticLayout);
}

function edit(part: OoxmlPart, random: Random): OoxmlPart {
  const body = part.root.children[0]!;
  if (body.kind === 'textValue') throw new Error('no body');
  const paragraphs = body.children.filter((child) => child.kind === 'paragraph');
  const at = random(paragraphs.length);
  const { id } = paragraphs[at]!;
  const text = random(2) ? 'x' : 'many words '.repeat(9);
  const ops: Parameters<typeof applyTreeOp>[1][] = [
    { op: 'insertText', paragraphId: id, offset: 0, text },
    { op: 'splitParagraph', paragraphId: id, offset: 0 },
    { op: 'joinParagraphs', firstId: id, secondId: paragraphs[at + 1]?.id ?? id },
  ];
  const result = applyTreeOp(part, ops[random(ops.length)]!);
  return result.ok ? result.part : part;
}

const KINDS: Readonly<Record<string, Wanted>> = {
  'pictures and tables': { from: 'text', noFrames: true, tables: true, pictures: 'cells' },
  'pictures, frames and tables': { from: 'both', caps: true, tables: true, pictures: 'cells' },
  'pictures and frames in sections': { from: 'text', caps: true, sections: true, pictures: 'text' },
};

for (const [name, wanted] of Object.entries(KINDS))
  test(`${name}: any order of edits, undo and dropped passes gives fresh pages`, () => {
    const did = { edit: 0, undo: 0, dropped: 0 };
    let [filled, all] = [0, 0];
    for (let seed = 1; seed <= 12; seed += 1) {
      const { part, options } = document(randomBody(seed, wanted), seed % 2 ? 15 : 12);
      const optionsOf = (version: OoxmlPart) => ({
        ...options,
        inlineDrawingLayout: layoutContext(version),
      });
      const random = randomFrom(seed + 900);
      const session = createLayoutSession();
      const history = [part];
      let [at, revision] = [0, 1];
      layoutSemanticDocument(part, revision, { ...options, session });
      for (let step = 0; step < 14; step += 1) {
        if (random(3) === 0 && history.length > 1) {
          at = random(history.length);
          did.undo += 1;
        } else {
          const next = edit(history[at]!, random);
          if (next === history[at]) continue;
          history.splice(at + 1, history.length, next);
          at += 1;
          did.edit += 1;
        }
        revision += 1;
        const version = history[at]!;
        const own = { ...optionsOf(version), session };
        if (random(3) === 0) {
          const steps = layoutSemanticDocumentSteps(version, revision, own);
          let left = 1 + random(4);
          while (left > 0 && !steps.next().done) left -= 1;
          if (left === 0) {
            did.dropped += 1;
            continue;
          }
        }
        const layout = layoutSemanticDocument(version, revision, own);
        filled += session.story!.flow.filled;
        all += layout.pages.length;
        expect({ seed, step, pages: pagesOf(layout) }).toEqual({
          seed,
          step,
          pages: pagesOf(layoutSemanticDocument(version, revision, optionsOf(version))),
        });
      }
    }
    console.log(name, did, { filled, all });
    expect(Math.min(did.edit, did.undo, did.dropped)).toBeGreaterThan(10);
  }, 120_000);
